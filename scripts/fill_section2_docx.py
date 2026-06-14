from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph


ROOT = Path.cwd()
DOCS_DIR = [
    p for p in ROOT.iterdir()
    if p.is_dir() and p.name not in ("screenshots", "scripts", "docx_render_section1")
][0]
DOCX = [
    p for p in DOCS_DIR.glob("*.docx")
    if p.name.endswith("_I.docx") and not p.name.startswith("~$")
][0]
OUTPUT = DOCX.with_name(DOCX.stem.replace("_розділ_I", "_розділ_II") + DOCX.suffix)
SCHEMA_IMAGE = [
    p for p in DOCS_DIR.iterdir()
    if p.suffix.lower() == ".png" and "схема" in p.name.lower()
][0]


TABLE_ROWS = [
    ("Клієнти", "Зберігання контактних даних замовників логістичних послуг.", "Код_Клієнта, ПІБ, Назва_Компанії, Телефон, Email"),
    ("Замовлення", "Фіксація заявок, маршрутів, строків, статусів, вартості та призначеного транспорту.", "Код_Замовлення, Номер_Замовлення, Код_Клієнта, Код_Авто"),
    ("Автомобілі", "Облік транспортних засобів автопарку, їх статусу, водія та технічних параметрів.", "Код_Авто, Внутрішній_Номер, Держ_Номер, Код_Водія"),
    ("Співробітники", "Дані про водіїв, логістів, менеджерів і сервісний персонал.", "Код_Співробітника, ПІБ, Посада, Відділ"),
    ("Товари", "Номенклатура вантажів і товарів із ваговими, об’ємними та ціновими характеристиками.", "Код_Товару, Назва_Товару, Категорія, Ціна_Продажу"),
    ("Деталі_Замовлення", "Зв’язок замовлення з товарними позиціями, кількістю та сумою рядка.", "Код_Запису, Код_Замовлення, Код_Товару, Сума_Рядка"),
    ("Етапи_Доставки", "Послідовність етапів доставки та ознака їх виконання для розрахунку прогресу.", "Код_Етапу, Код_Замовлення, Порядок_Етапу, Виконано"),
    ("Постачальники", "Довідник постачальників товарів, пального й автотоварів.", "Код_Постачальника, Назва_Постачальника, Телефон"),
    ("Поставки", "Облік надходжень товарів від постачальників, кількості, вартості та оплати.", "Код_Поставки, Код_Постачальника, Код_Товару, Вартість_Партії"),
]


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    for p in cell.paragraphs:
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_width(cell, width_cm):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.first_child_found_in("w:tcW")
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width_cm * 567)))
    tc_w.set(qn("w:type"), "dxa")


def format_body(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)


def format_heading(paragraph):
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)
        run.bold = True


def format_caption(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)


def insert_paragraph_after(anchor, text="", style=None):
    new_p = OxmlElement("w:p")
    anchor._element.addnext(new_p)
    paragraph = Paragraph(new_p, anchor._parent)
    if style is not None:
        paragraph.style = style
    if text:
        paragraph.add_run(text)
    return paragraph


def move_block_after(anchor, block_element):
    anchor._element.addnext(block_element)


def insert_paragraph_after_table(table, doc, text="", style=None):
    new_p = OxmlElement("w:p")
    table._tbl.addnext(new_p)
    paragraph = Paragraph(new_p, doc._body)
    if style is not None:
        paragraph.style = style
    if text:
        paragraph.add_run(text)
    return paragraph


def delete_paragraph(paragraph):
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None


def find_heading(doc, startswith):
    for para in doc.paragraphs:
        if para.text.strip().startswith(startswith):
            return para
    raise RuntimeError(f"Heading not found: {startswith}")


def remove_between(doc, start_para, end_para):
    deleting = False
    for para in list(doc.paragraphs):
        if para._element is start_para._element:
            deleting = True
            continue
        if para._element is end_para._element:
            break
        if deleting:
            delete_paragraph(para)


def add_paragraph(anchor, text, style_name="Normal", caption=False, heading=False):
    paragraph = insert_paragraph_after(anchor, text, style=style_name)
    if caption:
        format_caption(paragraph)
    elif heading:
        format_heading(paragraph)
    else:
        format_body(paragraph)
    return paragraph


def add_table(anchor, doc):
    caption = add_paragraph(anchor, "Таблиця 2.1 - Структура таблиць бази даних ТОВ «ДЖОРІС ГРУП»", caption=True)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table._tbl.getparent().remove(table._tbl)
    caption._element.addnext(table._tbl)

    widths = (3.2, 7.1, 5.2)
    headers = ("Таблиця", "Призначення", "Ключові поля")
    for i, text in enumerate(headers):
        set_cell_text(table.rows[0].cells[i], text, bold=True)
        set_cell_shading(table.rows[0].cells[i], "D9EAF7")
        set_cell_width(table.rows[0].cells[i], widths[i])

    for row_data in TABLE_ROWS:
        cells = table.add_row().cells
        for i, text in enumerate(row_data):
            set_cell_text(cells[i], text)
            set_cell_width(cells[i], widths[i])

    return table


def add_picture(anchor, doc):
    image_para = insert_paragraph_after(anchor, style=doc.styles["Normal"])
    image_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image_para.paragraph_format.first_line_indent = Cm(0)
    image_para.paragraph_format.line_spacing = 1.0
    image_para.add_run().add_picture(str(SCHEMA_IMAGE), width=Cm(15.5))
    caption = add_paragraph(
        image_para,
        "Рисунок 2.1 - Схема зв’язків бази даних ТОВ «ДЖОРІС ГРУП»",
        caption=True,
    )
    return caption


def main():
    doc = Document(str(DOCX))
    section2 = find_heading(doc, "РОЗДІЛ ІІ")
    section3 = find_heading(doc, "РОЗДІЛ ІІІ")

    remove_between(doc, section2, section3)

    anchor = section2

    anchor = add_paragraph(anchor, "2.1\tОпис логічної структури та схеми даних", style_name="Heading 2", heading=True)
    anchor = add_paragraph(
        anchor,
        "База даних веб-модуля ТОВ «ДЖОРІС ГРУП» призначена для централізованого збереження інформації про клієнтів, замовлення, транспортні засоби, співробітників, товари, постачальників, поставки та етапи доставки. Її логічна структура побудована за реляційним принципом: кожна таблиця описує окрему сутність предметної області, а зв’язки між сутностями реалізовано через зовнішні ключі.",
    )
    anchor = add_paragraph(
        anchor,
        "Під час проєктування структури було виділено дев’ять основних таблиць: «Клієнти», «Замовлення», «Автомобілі», «Співробітники», «Товари», «Деталі_Замовлення», «Етапи_Доставки», «Постачальники» і «Поставки». Такий поділ дозволяє уникнути дублювання інформації та забезпечує зручне розширення системи в майбутньому.",
    )
    anchor = add_paragraph(
        anchor,
        "Загальна схема зв’язків між таблицями наведена на рис. 2.1. Вона демонструє, що центральною сутністю системи є таблиця «Замовлення», яка пов’язує клієнта, відповідального співробітника, автомобіль, товарні позиції та етапи доставки.",
    )
    anchor = add_picture(anchor, doc)
    table = add_table(anchor, doc)
    anchor = insert_paragraph_after_table(table, doc, style="Normal")
    format_body(anchor)
    anchor = add_paragraph(
        anchor,
        "Основним зв’язком у моделі є відношення «Клієнти» - «Замовлення», оскільки один клієнт може створити багато заявок на перевезення або постачання. Таблиця «Замовлення» також пов’язана з таблицею «Автомобілі», що дозволяє визначати транспортний засіб, призначений для виконання конкретного маршруту. Через поле «Код_Співробітника» замовлення може бути закріплене за логістом або менеджером, а через поле «Код_Водія» таблиця «Автомобілі» пов’язується зі співробітником-водієм.",
    )
    anchor = add_paragraph(
        anchor,
        "Для деталізації складу вантажу використано таблицю «Деталі_Замовлення», яка реалізує зв’язок між замовленнями та товарами. Окремо винесено таблицю «Етапи_Доставки», де зберігається послідовність виконання доставки: прийняття заявки, завантаження, перебування в дорозі та завершення доставки. Таблиці «Постачальники» і «Поставки» забезпечують облік надходження товарів та зв’язок поставок із конкретними товарними позиціями.",
    )
    anchor = add_paragraph(
        anchor,
        "Структура бази даних відповідає принципам третьої нормальної форми. Кожна таблиця має власний первинний ключ формату «Код_*», повторювані групи винесено в окремі таблиці, а неключові атрибути залежать від первинного ключа своєї сутності. Наприклад, дані про клієнта не дублюються в кожному замовленні, а зберігаються один раз у таблиці «Клієнти» та підключаються через зовнішній ключ.",
    )

    anchor = add_paragraph(anchor, "2.2\tРеалізація бази даних у середовищі SQLite", style_name="Heading 2", heading=True)
    anchor = add_paragraph(
        anchor,
        "Фізична реалізація бази даних виконана у середовищі SQLite. Основний файл бази має назву joris_group.db і розташований у кореневій папці проєкту. Використання SQLite є доцільним для даного веб-модуля, оскільки база зберігається в одному файлі, не потребує окремого серверного розгортання та підтримує реляційні зв’язки, транзакції, обмеження цілісності й SQL-представлення.",
    )
    anchor = add_paragraph(
        anchor,
        "У таблицях застосовано основні типи даних SQLite: INTEGER для ідентифікаторів, кількостей і логічних ознак, TEXT для текстових полів, дат і статусів, REAL для вартостей, ваги, об’єму та відсоткових показників. Первинні ключі створено з використанням конструкції INTEGER PRIMARY KEY AUTOINCREMENT, що забезпечує автоматичну генерацію унікальних кодів записів.",
    )
    anchor = add_paragraph(
        anchor,
        "Зовнішні ключі FOREIGN KEY використовуються для підтримки зв’язків між таблицями. Наприклад, поле «Код_Клієнта» в таблиці «Замовлення» посилається на таблицю «Клієнти», поле «Код_Авто» - на таблицю «Автомобілі», а поле «Код_Замовлення» у таблицях «Деталі_Замовлення» та «Етапи_Доставки» - на відповідне замовлення. Для залежних записів використано правило ON DELETE CASCADE, яке дозволяє автоматично видаляти деталі та етапи разом із замовленням.",
    )
    anchor = add_paragraph(
        anchor,
        "Для окремих полів задано обмеження CHECK. Зокрема, статус автомобіля може набувати лише значень «Вільний» або «Зайнятий», а поле «Виконано» в таблиці «Етапи_Доставки» обмежене значеннями 0 і 1. Такі правила зменшують ризик внесення некоректних даних і підвищують надійність роботи аналітичного блоку.",
    )
    anchor = add_paragraph(
        anchor,
        "База наповнена реалістичними тестовими даними для ТОВ «ДЖОРІС ГРУП»: 8 автомобілів, 7 клієнтів, 7 співробітників, 8 товарів, 3 постачальники, 6 поставок, 7 замовлень, 7 записів у деталях замовлень і 28 етапів доставки. Такого набору достатньо для демонстрації роботи веб-модуля, перевірки зв’язків між таблицями та тестування розрахунку прогресу доставки.",
    )

    anchor = add_paragraph(anchor, "2.3\tПеревірка цілісності, аналітичні представлення та інтеграція з веб-модулем", style_name="Heading 2", heading=True)
    anchor = add_paragraph(
        anchor,
        "Для забезпечення цілісності даних у серверній частині активовано режим PRAGMA foreign_keys = ON. Це означає, що SQLite перевіряє відповідність зовнішніх ключів під час додавання або зміни записів. Додатково структура бази перевіряється через PRAGMA foreign_key_check, що дозволяє переконатися у відсутності порушених зв’язків між таблицями.",
    )
    anchor = add_paragraph(
        anchor,
        "Для аналітичного блоку створено чотири службові SQL-представлення. Представлення «vw_Прогрес_Замовлень» обчислює кількість усіх етапів доставки, кількість виконаних етапів і відсоток прогресу для кожного замовлення. Представлення «vw_Завантаженість_Автопарку» визначає загальну кількість автомобілів, кількість вільних і зайнятих транспортних засобів, а також відсоток завантаженості автопарку.",
    )
    anchor = add_paragraph(
        anchor,
        "Представлення «vw_Активні_Маршрути» формує зведення поточних маршрутів із даними про клієнта, автомобіль, водія, маршрут, відстань, вагу вантажу та прогрес виконання. Представлення «vw_Фінанси_Замовлень» порівнює планову і фактичну вартість логістики, а також враховує суму товарних позицій у замовленні. Завдяки цьому аналітична логіка відокремлена від інтерфейсу і може повторно використовуватися серверною частиною.",
    )
    anchor = add_paragraph(
        anchor,
        "Інтеграція бази даних із веб-модулем реалізована через файл server.js. Сервер працює як API на адресі http://localhost:3000, підключається до файлу joris_group.db і обробляє запити клієнтської частини. Запит GET /api/fleet повертає дані автопарку, POST /api/orders створює нового клієнта, замовлення та стандартні етапи доставки, а GET /api/orders/{номер} надає інформацію для трекінгу замовлення.",
    )
    anchor = add_paragraph(
        anchor,
        "У модулі трекінгу прогрес доставки визначається за формулою P = (N виконаних етапів / N усіх етапів) × 100 %. Вхідними даними для цієї формули є записи таблиці «Етапи_Доставки», а результат відображається у веб-інтерфейсі у вигляді відсотка виконання. Додатково сервер формує розширену оцінку виконання замовлення з урахуванням строків доставки, призначеного автомобіля, вагового та об’ємного завантаження, штрафних коефіцієнтів і статусу ризику.",
    )
    anchor = add_paragraph(
        anchor,
        "Отже, база даних joris_group.db є основою всієї інформаційної системи. Вона забезпечує структуроване збереження даних, контроль цілісності, підтримку аналітичних запитів і безпосередню взаємодію з веб-модулем моніторингу автопарку та оптимізації логістики ТОВ «ДЖОРІС ГРУП».",
    )

    doc.save(str(OUTPUT))
    print(OUTPUT)


if __name__ == "__main__":
    main()
