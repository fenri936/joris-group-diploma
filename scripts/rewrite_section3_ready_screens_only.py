from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph
from lxml import etree


ROOT = Path.cwd()
DOCS_DIR = [
    p for p in ROOT.iterdir()
    if p.is_dir() and p.name not in (
        "screenshots",
        "scripts",
        "docx_render_section1",
        "docx_render_section2",
        "docx_render_section3",
    )
][0]
DOCX = [
    p for p in DOCS_DIR.glob("*.docx")
    if p.name.endswith("_III.docx") and not p.name.startswith("~$")
][0]
PRACTICE = [
    p for p in DOCS_DIR.glob("*.docx")
    if "22_1" in p.name and not p.name.startswith("~$")
][0]


FIGURES = [
    {
        "rid": ["rId21", "rId22", "rId23"],
        "caption": "Рисунок 3.1 - Головна сторінка сайту підприємства ТОВ «ДЖОРІС ГРУП»",
        "lead": "Готова головна сторінка сайту поєднує презентаційний банер, форму швидкого замовлення та інформаційні блоки про переваги підприємства; її фрагменти наведено на рис. 3.1.",
    },
    {
        "rid": ["rId24"],
        "caption": "Рисунок 3.2 - Сторінка-дашборд моніторингу автопарку",
        "lead": "Реалізований дашборд автопарку з динамічними лічильниками та таблицею транспортних засобів показано на рис. 3.2.",
    },
    {
        "rid": ["rId25"],
        "caption": "Рисунок 3.3 - Сторінка контактної інформації та реквізитів",
        "lead": "Фінальний вигляд сторінки контактів із реквізитами підприємства та картою розташування наведено на рис. 3.3.",
    },
    {
        "rid": ["rId26"],
        "caption": "Рисунок 3.4 - Робота веб-форми зворотного зв’язку",
        "lead": "Після успішної відправки заявки користувач отримує підтвердження з номером створеного звернення, що показано на рис. 3.4.",
    },
    {
        "rid": ["rId27"],
        "caption": "Рисунок 3.5 - Фрагмент логіки розрахунково-пошукового модуля відстеження вантажу",
        "lead": "Фрагмент реалізації логіки пошуку замовлення та розрахунку прогресу доставки наведено на рис. 3.5.",
    },
    {
        "rid": ["rId28"],
        "caption": "Рисунок 3.6 - Тестування логіки пошуку неіснуючого замовлення",
        "lead": "Для перевірки обробки помилкових даних було протестовано введення неіснуючого номера замовлення; результат показано на рис. 3.6.",
    },
]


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


def add_picture(anchor, image_path, width_cm=15.5):
    paragraph = insert_paragraph_after(anchor, style="Normal")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.0
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.add_run().add_picture(str(image_path), width=Cm(width_cm))
    return paragraph


def add_caption(anchor, text):
    paragraph = insert_paragraph_after(anchor, text, style="Normal")
    format_caption(paragraph)
    return paragraph


def add_figure(anchor, fig, image_paths):
    anchor = add_paragraph(anchor, fig["lead"])
    for rid in fig["rid"]:
        anchor = add_picture(anchor, image_paths[rid])
    return add_caption(anchor, fig["caption"])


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


def extract_images(tmp_dir):
    with ZipFile(PRACTICE) as z:
        rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        relmap = {rel.get("Id"): rel.get("Target") for rel in rels}
        images = {}
        for fig in FIGURES:
            for rid in fig["rid"]:
                target = relmap[rid]
                source = "word/" + target if not target.startswith("word/") else target
                out_path = Path(tmp_dir) / f"{rid}{Path(target).suffix or '.png'}"
                out_path.write_bytes(z.read(source))
                images[rid] = out_path
    return images


def main():
    doc = Document(str(DOCX))
    section3 = find_heading(doc, "РОЗДІЛ ІІІ")
    section4 = find_heading(doc, "РОЗДІЛ ІV")
    remove_between(doc, section3, section4)

    with TemporaryDirectory() as tmp_dir:
        images = extract_images(tmp_dir)
        anchor = section3

        anchor = add_paragraph(anchor, "3.1\tПередпроєктне дослідження та UX-проєктування структури сайту", style_name="Heading 2", heading=True)
        anchor = add_paragraph(
            anchor,
            "Передпроєктне дослідження веб-модуля ТОВ «ДЖОРІС ГРУП» було спрямоване на визначення основних сценаріїв взаємодії користувача із системою. Індивідуальним завданням є реалізація веб-модуля та аналітичного блоку для моніторингу завантаженості автопарку й оптимізації логістики підприємства. Тому структура сайту має поєднувати інформаційні сторінки, інструменти швидкого зв’язку, перегляд автопарку та функцію відстеження замовлення.",
        )
        anchor = add_paragraph(
            anchor,
            "Головною метою сайту є автоматизація процесів збору заявок і впровадження системи онлайн-моніторингу власного автопарку. Додатковими цілями є спрощення комунікації з B2B-клієнтами, надання клієнту можливості самостійно перевіряти статус доставки та відображення контактних даних і реквізитів підприємства для зручного документообігу.",
        )
        anchor = add_paragraph(
            anchor,
            "На етапі UX-проєктування структуру веб-ресурсу було поділено на логічні зони: головну сторінку, модуль моніторингу автопарку, сторінку відстеження вантажу та сторінку контактної інформації. Такий поділ забезпечує зрозумілий шлях користувача від ознайомлення з підприємством до створення заявки або перевірки поточного замовлення.",
        )

        anchor = add_paragraph(anchor, "3.2\tВізуальне рішення, UI-дизайн та адаптивність інтерфейсу", style_name="Heading 2", heading=True)
        anchor = add_paragraph(
            anchor,
            "Візуальне рішення веб-модуля орієнтоване на сферу логістики та B2B-обслуговування. Інтерфейс виконано в стриманій корпоративній стилістиці: основою є світлий фон, контрастний темний текст, графітові інформаційні блоки та помаранчеві акценти для кнопок і важливих елементів керування. Така кольорова схема підкреслює діловий характер сайту й водночас допомагає швидко знаходити активні дії.",
        )
        anchor = add_paragraph(
            anchor,
            "Типографіка побудована на поєднанні читабельного основного шрифту для текстових блоків і більш виразного шрифту для заголовків. Заголовки мають більший розмір і насиченість, що формує чітку ієрархію сторінки, а основний текст і підписи залишаються достатньо компактними для зручного перегляду інформації. Кнопки оформлено як помітні прямокутні елементи з контрастним кольором, плавною зміною стану при наведенні та зрозумілими підписами дій.",
        )
        anchor = add_paragraph(
            anchor,
            "Адаптивність реалізовано за рахунок гнучких сіток, перенесення блоків у вертикальну структуру на малих екранах і мобільного меню. На широких екранах інформаційні секції розміщуються у кілька колонок, що дозволяє ефективно використовувати простір, а на смартфонах блоки перебудовуються один під одним. Таблиці, форми та картки мають достатні відступи, щоб користувач міг комфортно працювати із сайтом як на комп’ютері, так і на мобільному пристрої.",
        )
        anchor = add_figure(anchor, FIGURES[0], images)
        anchor = add_figure(anchor, FIGURES[1], images)
        anchor = add_figure(anchor, FIGURES[2], images)

        anchor = add_paragraph(anchor, "3.3\tТехнічна реалізація та верстка веб-модуля", style_name="Heading 2", heading=True)
        anchor = add_paragraph(
            anchor,
            "Технічна реалізація веб-модуля виконана засобами HTML, CSS і JavaScript. Структура сторінок розміщена в одному HTML-файлі за принципом Single Page Application: основні розділи сайту присутні в документі одночасно, але відображаються користувачу по черзі залежно від вибраного пункту меню. Це спрощує навігацію та робить перемикання між вкладками швидким.",
        )
        anchor = add_paragraph(
            anchor,
            "HTML використано для побудови семантичного каркаса сторінок: навігації, банерів, форм, таблиць автопарку, карток замовлень і контактних блоків. CSS відповідає за оформлення, адаптивність, типографіку, кольорові індикатори станів і візуальні реакції кнопок. JavaScript реалізує інтерактивну логіку: перемикання сторінок, роботу мобільного меню, запити до API, обробку форми заявки та відображення результатів трекінгу.",
        )
        anchor = add_paragraph(
            anchor,
            "Актуальна реалізація не використовує проміжне ручне перенесення даних. Веб-модуль взаємодіє з локальним сервером server.js, який працює як API на адресі http://localhost:3000 та підключається до SQLite-бази joris_group.db. Дані автопарку завантажуються через запит GET /api/fleet, а заявка користувача надсилається методом POST /api/orders.",
        )
        anchor = add_paragraph(
            anchor,
            "Після відправлення форми сервер зберігає дані клієнта в таблиці «Клієнти», створює запис у таблиці «Замовлення» та формує стандартні етапи в таблиці «Етапи_Доставки». Завдяки цьому заявка одразу стає частиною єдиної бази даних і може використовуватися для подальшого трекінгу та аналітики.",
        )
        anchor = add_paragraph(
            anchor,
            "Модуль відстеження вантажу працює за номером замовлення. Після введення коду сайт надсилає запит до API, отримує дані про маршрут, автомобіль, статус і етапи доставки, а потім розраховує прогрес за формулою P = (N виконаних етапів / N усіх етапів) × 100 %. Додатково в інтерфейсі передбачено кнопку «Показати розширений розрахунок», під якою приховано оцінку виконання з урахуванням строків, завантаження автомобіля, штрафів і ризику.",
        )
        for fig in FIGURES[3:]:
            anchor = add_figure(anchor, fig, images)
        anchor = add_paragraph(
            anchor,
            "Тестування веб-модуля підтвердило працездатність основних сценаріїв: завантаження автопарку з бази даних, створення заявки, відображення повідомлення про успіх, пошук існуючого замовлення та коректну обробку помилкового номера. Отже, реалізований веб-модуль забезпечує зовнішню взаємодію з клієнтом і водночас працює як частина єдиної інформаційної системи ТОВ «ДЖОРІС ГРУП».",
        )

    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
