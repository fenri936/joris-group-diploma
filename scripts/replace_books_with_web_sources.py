from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


ROOT = Path.cwd()
DOCS_DIR = next(
    p
    for p in ROOT.iterdir()
    if p.is_dir() and p.name not in {"screenshots", "scripts"} and "документы" in p.name
)
DOCX = next(p for p in DOCS_DIR.glob("*.docx") if p.name.startswith("КР_"))

WEB_SOURCES = [
    ("HTML: HyperText Markup Language / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/HTML"),
    ("CSS: Cascading Style Sheets / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/CSS"),
    ("JavaScript Guide / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/JavaScript/Guide"),
    ("Fetch API / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/API/Fetch_API"),
    ("Document Object Model (DOM) / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/API/Document_Object_Model"),
    ("HTTP / Node.js Documentation. URL: ", "https://nodejs.org/api/http.html"),
    ("SQLite / Node.js Documentation. URL: ", "https://nodejs.org/api/sqlite.html"),
    ("SQLite Documentation / SQLite. URL: ", "https://sqlite.org/docs.html"),
    ("CREATE TABLE / SQLite Documentation. URL: ", "https://www.sqlite.org/lang_createtable.html"),
    ("SQLite Foreign Key Support / SQLite Documentation. URL: ", "https://www.sqlite.org/foreignkeys.html"),
    ("CREATE VIEW / SQLite Documentation. URL: ", "https://www.sqlite.org/lang_createview.html"),
    ("SELECT / SQLite Documentation. URL: ", "https://www.sqlite.org/lang_select.html"),
    ("Datatypes In SQLite / SQLite Documentation. URL: ", "https://www.sqlite.org/datatype3.html"),
    ("SQL Injection Prevention Cheat Sheet / OWASP Cheat Sheet Series. URL: ", "https://cheatsheetseries.owasp.org/cheatsheets/SQL_Injection_Prevention_Cheat_Sheet.html"),
    ("HTML Standard / WHATWG. URL: ", "https://html.spec.whatwg.org/"),
    ("CSS / W3C Standards and Drafts. URL: ", "https://www.w3.org/Style/CSS/"),
    ("ECMAScript Language Specification / ECMA International. URL: ", "https://tc39.es/ecma262/"),
    ("Web Content Accessibility Guidelines (WCAG) 2.2 / W3C Recommendation. URL: ", "https://www.w3.org/TR/WCAG22/"),
    ("HTTP response status codes / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/HTTP/Reference/Status"),
    ("Using FormData Objects / MDN Web Docs. URL: ", "https://developer.mozilla.org/en-US/docs/Web/API/XMLHttpRequest_API/Using_FormData_Objects"),
]

PARAGRAPH_REPLACEMENTS = {
    "Кваліфікаційна робота складається з": "Кваліфікаційна робота складається з 50 стор., 18 рис., 6 табл., 20 бібліографічних посилань, 3 додатки.",
    "Методи дослідження базуються на системному аналізі предметної області": "Методи дослідження базуються на системному аналізі предметної області, принципах проєктування реляційних баз даних, методах веб-програмування, алгоритмізації розрахункових задач і тестуванні програмних модулів [1; 2; 3; 6; 7; 8]. У роботі використано HTML, CSS і JavaScript для побудови клієнтської частини, Node.js для створення серверного API, SQLite для збереження структурованих даних, а також SQL-представлення для формування узагальнених аналітичних показників [4; 7; 8; 11; 12].",
    "Під час виконання кваліфікаційної роботи було проаналізовано науково-технічну літературу": "Під час виконання кваліфікаційної роботи було проаналізовано офіційні електронні джерела та веб-документацію, що висвітлюють питання HTML-розмітки, CSS-оформлення, JavaScript-логіки, проєктування баз даних, серверної взаємодії та безпеки SQL-запитів. Оскільки тема роботи пов’язана з реалізацією веб-модуля та аналітичного блоку для моніторингу завантаженості автопарку, теоретична база охоплює не лише створення інтерфейсу користувача, а й організацію даних, обмін із сервером та побудову розрахункових алгоритмів [1; 2; 3; 6; 7; 8].",
    "У навчальному посібнику К. В. Двірничука та Д. О. Вацека": "Офіційна документація MDN Web Docs описує основні складові клієнтської веб-розробки: побудову структури сторінок засобами HTML, оформлення інтерфейсу за допомогою CSS та реалізацію інтерактивної поведінки елементів мовою JavaScript [1; 2; 3]. Ці положення є важливими для даної роботи, оскільки розроблений веб-модуль ТОВ «ДЖОРІС ГРУП» має забезпечувати не лише інформаційне представлення підприємства, а й практичну взаємодію користувача з даними: перегляд автопарку, подання заявки та відстеження статусу замовлення.",
    "Питання зручності інтерфейсу та логіки взаємодії користувача": "Питання зрозумілої структури інтерфейсу, коректної семантики сторінок і доступності веб-вмісту враховано з опорою на веб-документацію та рекомендації WCAG [1; 5; 18]. Для логістичного веб-модуля це має особливе значення, адже користувач повинен швидко знайти потрібну дію: переглянути транспортні засоби, створити заявку або перевірити поточний стан доставки.",
    "Окрему групу джерел становлять матеріали з веб-технологій": "Окрему групу джерел становлять офіційні матеріали з веб-технологій і практичного програмування, у яких розглядаються принципи побудови клієнтської частини, обробки подій, валідації форм та організації обміну даними між інтерфейсом і серверною частиною [3; 4; 5; 20]. У межах роботи ці підходи використано для зв’язку сайту з API-сервером: клієнтська частина надсилає запити до Node.js-сервера, отримує відповідь у форматі JSON і відображає актуальні дані з бази.",
    "Для реалізації аналітичного блоку важливими є джерела": "Для реалізації аналітичного блоку важливими є джерела з організації серверної логіки, роботи з SQLite та виконання SQL-запитів [6; 7; 8; 12]. У даній роботі вхідними параметрами розрахунків є кількість виконаних етапів доставки, загальна кількість етапів, планові та фактичні строки, вага й об’єм вантажу, вантажопідйомність і місткість автомобіля.",
    "Теоретичні положення системного аналізу та математичного моделювання": "Структуроване подання даних у SQLite дозволяє розглядати логістичну діяльність підприємства як сукупність пов’язаних сутностей: клієнтів, замовлень, автомобілів, співробітників, товарів, поставок і етапів доставки [8; 9; 10; 13]. Такий підхід дав змогу визначити сутності предметної області, побудувати реляційну структуру бази даних і сформувати аналітичні представлення для контролю прогресу замовлень, завантаженості автопарку, активних маршрутів і фінансових показників.",
    "Клієнтська частина сайту реалізована засобами HTML, CSS і JavaScript. HTML використано для побудови семантичної структури": "Клієнтська частина сайту реалізована засобами HTML, CSS і JavaScript. HTML використано для побудови семантичної структури сторінок, CSS - для оформлення інтерфейсу, адаптивності та візуального виділення важливих станів, а JavaScript - для інтерактивної поведінки, завантаження даних з API, обробки форми заявки та відображення результатів трекінгу [1; 2; 3; 4; 5].",
    "База даних веб-модуля ТОВ «ДЖОРІС ГРУП» є центральним рівнем": "База даних веб-модуля ТОВ «ДЖОРІС ГРУП» є центральним рівнем збереження інформації, від якого залежить робота форми заявки, моніторинг автопарку, трекінг доставки та формування аналітичних показників [8]. Вона містить дані про клієнтів, замовлення, автомобілі, співробітників, товари, постачальників, поставки, товарні позиції замовлень і послідовність етапів доставки.",
    "Під час проєктування було виділено дев’ять основних сутностей": "Під час проєктування було виділено дев’ять основних сутностей предметної області: «Клієнти», «Замовлення», «Автомобілі», «Співробітники», «Товари», «Деталі_Замовлення», «Етапи_Доставки», «Постачальники» і «Поставки». Кожна сутність винесена в окрему таблицю, щоб не дублювати однакові відомості в різних частинах системи та забезпечити цілісність даних відповідно до принципів створення таблиць і підтримки зовнішніх ключів у SQLite [9; 10].",
    "Для контролю цілісності у серверній частині активовано": "Для контролю цілісності у серверній частині активовано режим PRAGMA foreign_keys = ON. Завдяки цьому SQLite перевіряє зовнішні ключі під час додавання або зміни записів [10]. Додатково структура може перевірятися через PRAGMA foreign_key_check, що дозволяє виявити порушені зв’язки між таблицями.",
    "Для аналітичного блоку створено службові SQL-представлення": "Для аналітичного блоку створено службові SQL-представлення, побудовані на основі операторів CREATE VIEW та SELECT [11; 12]. Їх призначення та використання в системі наведено в табл. 2.3.",
    "На етапі UX-проєктування структуру веб-ресурсу": "На етапі UX-проєктування структуру веб-ресурсу було поділено на логічні зони: головну сторінку, модуль моніторингу автопарку, сторінку відстеження вантажу та сторінку контактної інформації з урахуванням принципів зручності й доступності веб-інтерфейсів [1; 5; 18]. Такий поділ забезпечує зрозумілий шлях користувача від ознайомлення з підприємством до створення заявки або перевірки поточного замовлення.",
    "Технічна реалізація веб-модуля виконана засобами HTML, CSS і JavaScript": "Технічна реалізація веб-модуля виконана засобами HTML, CSS і JavaScript, що відповідає базовому стеку клієнтської веб-розробки [1; 2; 3; 15; 16; 17]. Структура сторінок розміщена в одному HTML-файлі за принципом Single Page Application: основні розділи сайту присутні в документі одночасно, але відображаються користувачу по черзі залежно від вибраного пункту меню. Це спрощує навігацію та робить перемикання між вкладками швидким.",
    "HTML використано для побудови семантичного каркаса": "HTML використано для побудови семантичного каркаса сторінок: навігації, банерів, форм, таблиць автопарку, карток замовлень і контактних блоків [1; 15]. CSS відповідає за оформлення, адаптивність, типографіку, кольорові індикатори станів і візуальні реакції кнопок [2; 16]. JavaScript реалізує інтерактивну логіку: перемикання сторінок, роботу мобільного меню, запити до API, обробку форми заявки та відображення результатів трекінгу [3; 17].",
    "Актуальна реалізація не використовує проміжне ручне перенесення": "Актуальна реалізація не використовує проміжне ручне перенесення даних. Веб-модуль взаємодіє з локальним сервером server.js, який працює як API на адресі http://localhost:3000 та підключається до SQLite-бази joris_group.db. Дані автопарку завантажуються через запит GET /api/fleet, а заявка користувача надсилається методом POST /api/orders; така взаємодія реалізована через Fetch API та обробку даних форми [4; 20].",
    "Прикладний аналітичний модуль призначений для оцінювання": "Прикладний аналітичний модуль призначений для оцінювання поточного стану логістичного замовлення на основі даних, отриманих із SQLite, та серверної обробки в Node.js [6; 7; 12]. На відміну від простого відображення статусу, модуль поєднує кількість виконаних етапів, наявність призначеного автомобіля, завантаження транспорту та дотримання строків. Завдяки цьому користувач бачить не лише текстовий статус, а й числову оцінку виконання.",
    "Технічна реалізація прикладного модуля виконана у файлах server.js": "Технічна реалізація прикладного модуля виконана у файлах server.js та main.js з використанням серверних можливостей Node.js, HTTP API та вбудованого модуля node:sqlite [6; 7]. Серверна частина отримує дані з SQLite-бази joris_group.db, виконує розрахунки та передає результат клієнтській частині у форматі JSON. Клієнтська частина відповідає за відображення картки замовлення, шкали прогресу, етапів доставки та розширеного аналітичного блоку.",
    "Функція calculateProgress(orderId) звертається": "Функція calculateProgress(orderId) звертається до таблиці «Етапи_Доставки», підраховує загальну кількість етапів, кількість виконаних етапів і кількість етапів, що залишилися. Робота з SQL-запитами виконується через серверний рівень, що дозволяє централізовано контролювати доступ до бази та зменшувати ризики некоректної обробки введених даних [12; 14]. Після цього сервер обчислює відсоток прогресу за формулою (4.1).",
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


def main():
    doc = Document(str(DOCX))

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        for start, replacement in PARAGRAPH_REPLACEMENTS.items():
            if text.startswith(start):
                paragraph.text = replacement
                format_body(paragraph)
                break

    heading = None
    appendix = None
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text == "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ":
            heading = paragraph
        elif text == "ДОДАТКИ" and heading is not None:
            appendix = paragraph
            break

    if heading is None or appendix is None:
        raise RuntimeError("Could not find bibliography block")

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
    for number, (prefix, url) in reversed(list(enumerate(WEB_SOURCES, start=1))):
        paragraph = insert_paragraph_after(anchor, style=doc.styles["Normal"])
        run = paragraph.add_run(f"{number}. {prefix}")
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.size = Pt(14)
        add_hyperlink(paragraph, url, url)
        format_body(paragraph, first_line=False)

    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
