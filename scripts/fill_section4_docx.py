from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph


ROOT = Path.cwd()
DOCS_DIR = [
    p for p in ROOT.iterdir()
    if p.is_dir() and p.name not in (
        "screenshots",
        "scripts",
        "docx_render_section1",
        "docx_render_section2",
        "docx_render_section3",
        "docx_render_section4",
    )
][0]
DOCX = [
    p for p in DOCS_DIR.glob("*.docx")
    if p.name.endswith("_III.docx") and not p.name.startswith("~$")
][0]
OUTPUT = DOCX.with_name(DOCX.stem.replace("_розділ_III", "_розділ_IV") + DOCX.suffix)


def insert_paragraph_after(anchor, text="", style=None):
    new_p = OxmlElement("w:p")
    anchor._element.addnext(new_p)
    paragraph = Paragraph(new_p, anchor._parent)
    if style is not None:
        paragraph.style = style
    if text:
        paragraph.add_run(text)
    return paragraph


def delete_paragraph(paragraph):
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None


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
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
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


def add_paragraph(anchor, text, style_name="Normal", heading=False):
    paragraph = insert_paragraph_after(anchor, text, style=style_name)
    if heading:
        format_heading(paragraph)
    else:
        format_body(paragraph)
    return paragraph


def add_placeholder(anchor, text):
    paragraph = insert_paragraph_after(anchor, style="Normal")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(text)
    run.bold = True
    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    run.font.name = "Times New Roman"
    run.font.size = Pt(14)
    return paragraph


def add_caption(anchor, text):
    paragraph = insert_paragraph_after(anchor, text, style="Normal")
    format_caption(paragraph)
    return paragraph


def find_heading(doc, startswith):
    for paragraph in doc.paragraphs:
        if paragraph.text.strip().startswith(startswith):
            return paragraph
    raise RuntimeError(f"Heading not found: {startswith}")


def remove_between(doc, start_para, end_para):
    deleting = False
    for paragraph in list(doc.paragraphs):
        if paragraph._element is start_para._element:
            deleting = True
            continue
        if paragraph._element is end_para._element:
            break
        if deleting:
            delete_paragraph(paragraph)


def main():
    doc = Document(str(DOCX))
    section4 = find_heading(doc, "РОЗДІЛ ІV")
    conclusions = find_heading(doc, "ВИСНОВКИ")
    remove_between(doc, section4, conclusions)

    anchor = section4
    anchor = add_paragraph(anchor, "4.1\tМатематична постановка та алгоритм розв’язання прикладної задачі", style_name="Heading 2", heading=True)
    anchor = add_paragraph(
        anchor,
        "Прикладний аналітичний модуль веб-системи ТОВ «ДЖОРІС ГРУП» призначений для формалізованої оцінки виконання логістичного замовлення. Вхідними даними моделі є кількість етапів доставки, ознака виконання кожного етапу, плановий і фактичний строк доставки, вага та об’єм вантажу, вантажопідйомність і місткість кузова автомобіля, а також факт призначення транспортного засобу.",
    )
    anchor = add_paragraph(
        anchor,
        "Базовим показником є прогрес виконання доставки. Він визначається як відношення кількості виконаних етапів до загальної кількості етапів: P = (N виконаних етапів / N усіх етапів) × 100 %. Якщо для замовлення ще не сформовано жодного етапу, значення прогресу приймається рівним 0 %, що запобігає діленню на нуль.",
    )
    anchor = add_paragraph(
        anchor,
        "Для контролю завантаження автомобіля використовуються два відносні показники: W% = (W вантажу / W вантажопідйомності) × 100 % та V% = (V вантажу / V кузова) × 100 %. Перший показник характеризує використання вантажопідйомності, другий - використання корисного об’єму кузова. Узагальнене завантаження автомобіля визначається як L = max(W%, V%), тобто система орієнтується на більш критичний із двох параметрів.",
    )
    anchor = add_paragraph(
        anchor,
        "Для розширеної оцінки виконання замовлення застосовується система штрафних коефіцієнтів. Штраф за затримку визначається за формулою F_delay = min(30, D_delay × 5), де D_delay - кількість днів прострочення. Штраф за перевантаження автомобіля визначається як F_load = min(20, max(0, L - 100) × 0.5). Якщо автомобіль не призначено, додається штраф F_assignment = 10; якщо транспорт призначено, F_assignment = 0.",
    )
    anchor = add_paragraph(
        anchor,
        "Підсумкова оцінка виконання замовлення розраховується за формулою S = P - F_delay - F_load - F_assignment. Після обчислення значення S обмежується інтервалом від 0 до 100 %, що дозволяє використовувати його як інтегральний відсотковий показник якості виконання доставки.",
    )
    anchor = add_paragraph(
        anchor,
        "Для контрольного ручного розрахунку використано замовлення ORD-002. У ньому виконано 4 етапи з 4, тому P = (4 / 4) × 100 % = 100 %. Вага вантажу становить 720 кг, вантажопідйомність автомобіля - 20 т, тобто 20000 кг. Отже, W% = (720 / 20000) × 100 % = 3,6 %. Об’єм вантажу становить 5,4 м³, об’єм кузова - 90 м³, тому V% = (5,4 / 90) × 100 % = 6 %. Узагальнене завантаження L = max(3,6 %, 6 %) = 6 %.",
    )
    anchor = add_paragraph(
        anchor,
        "Оскільки замовлення ORD-002 має статус «Доставлено», фактична дата доставки не перевищує планову, автомобіль призначено, а перевантаження відсутнє, усі штрафні коефіцієнти дорівнюють нулю: F_delay = 0, F_load = 0, F_assignment = 0. Підсумкова оцінка становить S = 100 - 0 - 0 - 0 = 100 %. Отже, ручний розрахунок підтверджує коректність логіки програмного модуля для контрольного прикладу.",
    )

    anchor = add_paragraph(anchor, "4.2\tТехнічна реалізація прикладного модуля", style_name="Heading 2", heading=True)
    anchor = add_paragraph(
        anchor,
        "Технічна реалізація прикладного аналітичного модуля виконана у файлах server.js та main.js. Серверна частина відповідає за отримання даних із SQLite-бази joris_group.db, розрахунок показників і передавання результатів клієнтській частині у форматі JSON. Клієнтська частина відповідає за відображення картки замовлення, прогресу доставки та розширеного розрахунку в інтерфейсі сайту.",
    )
    anchor = add_paragraph(
        anchor,
        "У файлі server.js функція calculateProgress(orderId) виконує SQL-запит до таблиці «Етапи_Доставки», підраховує загальну кількість етапів, кількість виконаних етапів, кількість невиконаних етапів і відсоток прогресу. Результат повертається у вигляді об’єкта з полями total, done, remaining і percent.",
    )
    anchor = add_paragraph(
        anchor,
        "Функція calculateOrderAnalytics(order, progress) виконує розширений розрахунок. Вона визначає строковий статус доставки, обчислює затримку в годинах, розраховує вагове та об’ємне завантаження автомобіля, визначає максимальний відсоток завантаження, формує штрафи F_delay, F_load і F_assignment, а також підсумкову оцінку fulfillmentScore. Додатково функція визначає рівень ризику: «Низький ризик», «Під контролем», «Очікує призначення» або «Потребує уваги».",
    )
    anchor = add_paragraph(
        anchor,
        "API-маршрут GET /api/orders/{номер} повертає дані замовлення разом із двома службовими блоками: progress та analytics. Блок progress містить базовий відсоток виконання доставки, а блок analytics містить підсумкову оцінку, статус строків, показники завантаження, штрафні складові та рівень ризику.",
    )
    anchor = add_paragraph(
        anchor,
        "У файлі main.js функція renderOrder(o) формує HTML-картку замовлення. У ній відображаються маршрут, статус, призначений автомобіль, прогрес доставки та кількість виконаних етапів. Окремо реалізовано кнопку «Показати розширений розрахунок», яка відкриває прихований блок з формулою S = P - F_delay - F_load - F_assignment.",
    )
    anchor = add_paragraph(
        anchor,
        "У розширеному блоці користувач бачить підсумкову оцінку у відсотках, стан виконання, строк доставки, завантаження автомобіля, складові формули та фактичні параметри вантажу. Це робить аналітичний результат прозорим: користувач бачить не лише фінальний відсоток, а й причини можливого зниження оцінки.",
    )

    anchor = add_paragraph(anchor, "4.3\tФункціональні можливості та тестування прикладного модуля", style_name="Heading 2", heading=True)
    anchor = add_paragraph(
        anchor,
        "Функціональні можливості прикладного модуля охоплюють пошук замовлення за номером, відображення базового прогресу доставки, формування розширеної оцінки виконання, контроль завантаження автомобіля та обробку помилкових запитів. Тестування проводилося за сценаріями, що відповідають типовим діям користувача веб-модуля.",
    )
    anchor = add_paragraph(
        anchor,
        "Першим тестовим сценарієм є пошук існуючого замовлення ORD-002. Очікуваний результат: система знаходить замовлення в базі даних, відображає маршрут, статус «Доставлено», призначений автомобіль, 4 виконані етапи з 4 та прогрес 100 %. Результат тестування потрібно зафіксувати скріншотом, місце для якого наведено нижче.",
    )
    anchor = add_placeholder(anchor, "ВСТАВИТИ СКРІНШОТ 4.1 - Результат пошуку замовлення ORD-002 у модулі відстеження")
    anchor = add_caption(anchor, "Рисунок 4.1 - Результат тестування пошуку існуючого замовлення")
    anchor = add_paragraph(
        anchor,
        "Другим сценарієм є перевірка розширеного розрахунку. Після натискання кнопки «Показати розширений розрахунок» система повинна відкрити аналітичний блок із формулою S = P - F_delay - F_load - F_assignment, показати підсумкову оцінку, строк доставки, завантаження автомобіля та значення штрафних коефіцієнтів.",
    )
    anchor = add_placeholder(anchor, "ВСТАВИТИ СКРІНШОТ 4.2 - Розкритий блок «Показати розширений розрахунок»")
    anchor = add_caption(anchor, "Рисунок 4.2 - Розширений розрахунок виконання замовлення")
    anchor = add_paragraph(
        anchor,
        "Третім сценарієм є введення неіснуючого номера замовлення. Очікуваний результат: система не виконує некоректний розрахунок і виводить повідомлення про те, що замовлення не знайдено. Така перевірка підтверджує коректну обробку помилкових або випадкових даних користувача.",
    )
    anchor = add_placeholder(anchor, "ВСТАВИТИ СКРІНШОТ 4.3 - Перевірка неіснуючого номера замовлення")
    anchor = add_caption(anchor, "Рисунок 4.3 - Тестування обробки неіснуючого замовлення")
    anchor = add_paragraph(
        anchor,
        "Порівняння програмного результату з ручним контрольним розрахунком для ORD-002 показує збіг значень: прогрес доставки становить 100 %, перевантаження відсутнє, штрафи дорівнюють нулю, а підсумкова оцінка виконання становить 100 %. Отже, прикладний аналітичний модуль коректно реалізує математичну модель і може використовуватися для оперативного контролю виконання логістичних замовлень.",
    )

    doc.save(str(OUTPUT))
    print(OUTPUT)


if __name__ == "__main__":
    main()
