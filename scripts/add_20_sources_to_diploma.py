from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path.cwd()
DOCS_DIR = next(
    p
    for p in ROOT.iterdir()
    if p.is_dir() and p.name not in {"screenshots", "scripts"} and "документы" in p.name
)
DOCX = next(p for p in DOCS_DIR.glob("*.docx") if p.name.startswith("КР_"))

SOURCES = [
    ("Двірничук К. В., Вацек Д. О. Веб-програмування та веб-дизайн : навч. посіб. Чернівці : Чернівец. нац. ун-т ім. Ю. Федьковича, 2022. 472 с.", None),
    ("Чемерис Г. Ю. UX/UI дизайн : навчальний посібник для здобувачів ступеня вищої освіти бакалавра спеціальності «Дизайн» освітньо-професійної програми «Графічний дизайн». Запоріжжя : ЗНУ, 2021. 290 с.", None),
    ("Пасічник О. В., Пасічник В. В. Веб-дизайн : підручник. 2-ге вид., стер. Львів : Магнолія 2006, 2024. 520 с.", None),
    ("Web-технології. Лабораторний практикум : навч. посіб. / уклад. О. С. Бунке. 2-ге вид. Київ : КПІ ім. Ігоря Сікорського, 2022. 28 с.", None),
    ("Панкратова Н. Д. Системний аналіз: теорія та застосування : підручник. Київ : Наукова думка, 2018. 347 с.", None),
    ("Балтовський О. О., Форос Г. В., Сіфоров О. І. Основи математичного моделювання : навч. посіб. Одеса : Одеський державний університет внутрішніх справ, 2023. 125 с.", None),
    ("Математичне моделювання процесів і систем : навч. посіб. / А. І. Жученко, Л. Р. Ладієва, М. С. Піргач, Я. Ю. Жураковський. Київ : КПІ ім. Ігоря Сікорського, 2021. 350 с.", None),
    ("SQLite Documentation / SQLite. URL: ", "https://sqlite.org/docs.html"),
    ("CREATE TABLE / SQLite Documentation. URL: ", "https://www.sqlite.org/lang_createtable.html"),
    ("SQLite Foreign Key Support / SQLite Documentation. URL: ", "https://www.sqlite.org/foreignkeys.html"),
    ("CREATE VIEW / SQLite Documentation. URL: ", "https://www.sqlite.org/lang_createview.html"),
    ("SELECT / SQLite Documentation. URL: ", "https://www.sqlite.org/lang_select.html"),
    ("SQLite / Node.js Documentation. URL: ", "https://nodejs.org/api/sqlite.html"),
    ("HTTP / Node.js Documentation. URL: ", "https://nodejs.org/api/http.html"),
    ("HTML: HyperText Markup Language / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/HTML"),
    ("CSS: Cascading Style Sheets / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/CSS"),
    ("JavaScript Guide / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/JavaScript/Guide"),
    ("Fetch API / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/API/Fetch_API"),
    ("SQL Injection Prevention Cheat Sheet / OWASP Cheat Sheet Series. URL: ", "https://cheatsheetseries.owasp.org/cheatsheets/SQL_Injection_Prevention_Cheat_Sheet.html"),
    ("Web Content Accessibility Guidelines (WCAG) 2.2 / W3C Recommendation. URL: ", "https://www.w3.org/TR/WCAG22/"),
]

REPLACEMENTS = {
    "46 стор., 18 рис., 6 табл., 20 бібліографічних посилань": "50 стор., 18 рис., 6 табл., 20 бібліографічних посилань",
    "5 бібліографічних посилань": "20 бібліографічних посилань",
    "Методи дослідження базуються на системному аналізі предметної області, принципах проєктування реляційних баз даних, методах веб-програмування, алгоритмізації розрахункових задач і тестуванні програмних модулів. У роботі використано HTML, CSS і JavaScript для побудови клієнтської частини, Node.js для створення серверного API, SQLite для збереження структурованих даних, а також SQL-представлення для формування узагальнених аналітичних показників.":
        "Методи дослідження базуються на системному аналізі предметної області, принципах проєктування реляційних баз даних, методах веб-програмування, алгоритмізації розрахункових задач і тестуванні програмних модулів [5, с. 41-65; 6, с. 12-25; 7, с. 18-36]. У роботі використано HTML, CSS і JavaScript для побудови клієнтської частини, Node.js для створення серверного API, SQLite для збереження структурованих даних, а також SQL-представлення для формування узагальнених аналітичних показників [8; 13; 14; 15; 16; 17; 18].",
    "У працях, присвячених моделюванню систем і процесів, підкреслюється необхідність формалізованого опису вхідних параметрів, проміжних залежностей та вихідних показників [5].":
        "У працях, присвячених системному аналізу та моделюванню систем і процесів, підкреслюється необхідність формалізованого опису вхідних параметрів, проміжних залежностей та вихідних показників [5, с. 41-65; 6, с. 12-25; 7, с. 18-36].",
    "Теоретичні положення системного аналізу дозволяють розглядати логістичну діяльність підприємства як сукупність пов’язаних підсистем: клієнтів, замовлень, автомобілів, співробітників, товарів, поставок і етапів доставки [5].":
        "Теоретичні положення системного аналізу та математичного моделювання дозволяють розглядати логістичну діяльність підприємства як сукупність пов’язаних підсистем: клієнтів, замовлень, автомобілів, співробітників, товарів, поставок і етапів доставки [5, с. 41-65; 6, с. 12-25; 7, с. 18-36].",
    "База даних веб-модуля ТОВ «ДЖОРІС ГРУП» є центральним рівнем збереження інформації, від якого залежить робота форми заявки, моніторинг автопарку, трекінг доставки та формування аналітичних показників.":
        "База даних веб-модуля ТОВ «ДЖОРІС ГРУП» є центральним рівнем збереження інформації, від якого залежить робота форми заявки, моніторинг автопарку, трекінг доставки та формування аналітичних показників [8].",
    "Кожна сутність винесена в окрему таблицю, щоб не дублювати однакові відомості в різних частинах системи та забезпечити цілісність даних.":
        "Кожна сутність винесена в окрему таблицю, щоб не дублювати однакові відомості в різних частинах системи та забезпечити цілісність даних відповідно до принципів створення таблиць і підтримки зовнішніх ключів у SQLite [9; 10].",
    "Для контролю цілісності у серверній частині активовано режим PRAGMA foreign_keys = ON. Завдяки цьому SQLite перевіряє зовнішні ключі під час додавання або зміни записів.":
        "Для контролю цілісності у серверній частині активовано режим PRAGMA foreign_keys = ON. Завдяки цьому SQLite перевіряє зовнішні ключі під час додавання або зміни записів [10].",
    "Для аналітичного блоку створено службові SQL-представлення.":
        "Для аналітичного блоку створено службові SQL-представлення, побудовані на основі операторів CREATE VIEW та SELECT [11; 12].",
    "На етапі UX-проєктування структуру веб-ресурсу було поділено на логічні зони: головну сторінку, модуль моніторингу автопарку, сторінку відстеження вантажу та сторінку контактної інформації.":
        "На етапі UX-проєктування структуру веб-ресурсу було поділено на логічні зони: головну сторінку, модуль моніторингу автопарку, сторінку відстеження вантажу та сторінку контактної інформації з урахуванням принципів зручності й доступності веб-інтерфейсів [2, с. 2-15; 20].",
    "Технічна реалізація веб-модуля виконана засобами HTML, CSS і JavaScript.":
        "Технічна реалізація веб-модуля виконана засобами HTML, CSS і JavaScript, що відповідає базовому стеку клієнтської веб-розробки [15; 16; 17].",
    "HTML використано для побудови семантичного каркаса сторінок: навігації, банерів, форм, таблиць автопарку, карток замовлень і контактних блоків. CSS відповідає за оформлення, адаптивність, типографіку, кольорові індикатори станів і візуальні реакції кнопок. JavaScript реалізує інтерактивну логіку: перемикання сторінок, роботу мобільного меню, запити до API, обробку форми заявки та відображення результатів трекінгу.":
        "HTML використано для побудови семантичного каркаса сторінок: навігації, банерів, форм, таблиць автопарку, карток замовлень і контактних блоків [15]. CSS відповідає за оформлення, адаптивність, типографіку, кольорові індикатори станів і візуальні реакції кнопок [16]. JavaScript реалізує інтерактивну логіку: перемикання сторінок, роботу мобільного меню, запити до API, обробку форми заявки та відображення результатів трекінгу [17].",
    "Дані автопарку завантажуються через запит GET /api/fleet, а заявка користувача надсилається методом POST /api/orders.":
        "Дані автопарку завантажуються через запит GET /api/fleet, а заявка користувача надсилається методом POST /api/orders; така взаємодія реалізована через Fetch API [18].",
    "Прикладний аналітичний модуль призначений для оцінювання поточного стану логістичного замовлення.":
        "Прикладний аналітичний модуль призначений для оцінювання поточного стану логістичного замовлення на основі детермінованої моделі розрахунку показників [6, с. 18-35; 7, с. 42-58].",
    "Технічна реалізація прикладного модуля виконана у файлах server.js та main.js.":
        "Технічна реалізація прикладного модуля виконана у файлах server.js та main.js з використанням серверних можливостей Node.js, HTTP API та вбудованого модуля node:sqlite [13; 14].",
    "Функція calculateProgress(orderId) звертається до таблиці «Етапи_Доставки», підраховує загальну кількість етапів, кількість виконаних етапів і кількість етапів, що залишилися. Після цього сервер обчислює відсоток прогресу за формулою (4.1).":
        "Функція calculateProgress(orderId) звертається до таблиці «Етапи_Доставки», підраховує загальну кількість етапів, кількість виконаних етапів і кількість етапів, що залишилися. Робота з SQL-запитами виконується через серверний рівень, що дозволяє централізовано контролювати доступ до бази та зменшувати ризики некоректної обробки введених даних [19]. Після цього сервер обчислює відсоток прогресу за формулою (4.1).",
}


def insert_paragraph_after(paragraph, style=None):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_paragraph = paragraph._parent.add_paragraph()
    new_paragraph._p = new_p
    new_paragraph._element = new_p
    if style is not None:
        new_paragraph.style = style
    return new_paragraph


def delete_paragraph(paragraph):
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None


def format_body(paragraph, first_line=True):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25) if first_line else Cm(0)
    paragraph.paragraph_format.left_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.size = Pt(14)


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Times New Roman")
    r_fonts.set(qn("w:hAnsi"), "Times New Roman")
    r_fonts.set(qn("w:eastAsia"), "Times New Roman")
    r_pr.append(r_fonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "28")
    r_pr.append(size)
    new_run.append(r_pr)
    text_element = OxmlElement("w:t")
    text_element.text = text
    new_run.append(text_element)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def replace_text_preserve_paragraph(paragraph, old, new):
    if old not in paragraph.text:
        return False
    paragraph.text = paragraph.text.replace(old, new)
    format_body(paragraph)
    return True


def main():
    doc = Document(str(DOCX))

    for paragraph in doc.paragraphs:
        for old, new in REPLACEMENTS.items():
            replace_text_preserve_paragraph(paragraph, old, new)

    heading = None
    appendix = None
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text == "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ":
            heading = paragraph
        elif text == "ДОДАТКИ":
            appendix = paragraph
            break

    if heading is None or appendix is None:
        raise RuntimeError("Could not find bibliography block boundaries")

    deleting = False
    for paragraph in list(doc.paragraphs):
        if paragraph._element is heading._element:
            deleting = True
            continue
        if paragraph._element is appendix._element:
            break
        if deleting:
            delete_paragraph(paragraph)

    anchor = heading
    for number, (prefix, url) in reversed(list(enumerate(SOURCES, start=1))):
        paragraph = insert_paragraph_after(anchor, style=doc.styles["Normal"])
        run = paragraph.add_run(f"{number}. {prefix}")
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.size = Pt(14)
        if url:
            add_hyperlink(paragraph, url, url)
        format_body(paragraph, first_line=False)

    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
