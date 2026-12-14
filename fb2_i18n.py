"""Russian texts for the window of fb2_gui, and the language setting.

English is the language of the source code; RU maps each English text to its Russian
version. Texts with {fields} are filled in after translation. Messages that come from the
converter (picture notes, repairs, errors) are translated by pattern in message().
"""
import json
import os
import re
from pathlib import Path

LANGUAGES = {"en": "English", "ru": "Русский"}

RU = {
    # main window and menus
    "Settings": "Настройки",
    "Help": "Справка",
    "Readme": "Описание",
    "About": "О программе",
    "Input:": "Книга:",
    "Files…": "Файлы…",
    "Folder…": "Папка…",
    "Format:": "Формат:",
    "Output:": "Результат:",
    "Output folder:": "Папка результатов:",
    "Save as…": "Сохранить как…",
    "Choose…": "Выбрать…",
    "Convert": "Преобразовать",
    # settings window
    "{title} – Settings": "{title} – Настройки",
    "The converted book": "Преобразованная книга",
    "Levels in the table of contents:": "Уровней в оглавлении:",
    "Start on a new page:": "С новой страницы:",
    "All": "Все",
    "Never": "Никогда",
    "Each chapter": "Каждая глава",
    "Chapters and level-2 headings": "Главы и заголовки 2-го уровня",
    "Headings of levels 1 to 3": "Заголовки уровней 1–3",
    "Leave out pictures": "Без рисунков",
    "Leave out the cover and the title page": "Без обложки и титульной страницы",
    "Table of contents links in blue, underlined": "Ссылки оглавления синие, подчёркнутые",
    "Add a page about the book: annotation, series, translator, publisher":
        "Добавить страницу о книге: аннотация, серия, переводчик, издательство",
    "Show the cover as the file's picture in Windows Explorer (DOCX only)":
        "Показывать обложку как значок файла в Проводнике Windows (только DOCX)",
    "Page and text": "Страница и текст",
    "Font:": "Шрифт:",
    "Font size:": "Размер шрифта:",
    "Margins:": "Поля:",
    "Paper size:": "Размер бумаги:",
    "Standard (Calibri, headings Cambria)": "Стандартный (Calibri, заголовки Cambria)",
    "Narrow (1.5 cm)": "Узкие (1,5 см)",
    "Normal (2 cm)": "Обычные (2 см)",
    "Wide (2.5 cm)": "Широкие (2,5 см)",
    "Very wide (3 cm)": "Очень широкие (3 см)",
    "A4 (21 × 29.7 cm)": "A4 (21 × 29,7 см)",
    "A5 (14.8 × 21 cm)": "A5 (14,8 × 21 см)",
    "B5 (17.6 × 25 cm)": "B5 (17,6 × 25 см)",
    "US Letter (21.6 × 27.9 cm)": "Letter, США (21,6 × 27,9 см)",
    "EPUB and TXT files": "Файлы EPUB и TXT",
    "Make EPUB files with:": "Создавать EPUB с помощью:",
    "TXT file encoding:": "Кодировка файла TXT:",
    "LibreOffice, as before": "LibreOffice, как раньше",
    "This program itself (no LibreOffice needed)": "Самой программы (LibreOffice не нужен)",
    "UTF-8 (recommended)": "UTF-8 (рекомендуется)",
    "UTF-8 with a signature, for old Windows programs": "UTF-8 с подписью, для старых программ Windows",
    "Windows-1251 (Cyrillic, for old e-readers)": "Windows-1251 (кириллица, для старых читалок)",
    "KOI8-R (old Russian)": "KOI8-R (старая русская)",
    "UTF-16": "UTF-16",
    "Making EPUB files with LibreOffice is chosen in Settings, but LibreOffice is not "
    "installed on this computer.\n\nUse this program's own EPUB maker instead? "
    "It needs no LibreOffice.":
        "В Настройках выбрано создавать EPUB с помощью LibreOffice, но LibreOffice на этом "
        "компьютере не установлен.\n\nСоздавать EPUB самой программой? LibreOffice для этого не нужен.",
    "When converting many books at once": "При преобразовании нескольких книг сразу",
    "Name the results:": "Имена результатов:",
    "Same name as the book file": "Как у файла книги",
    "Author folder, then the title": "Папка автора, в ней название",
    "Author - Title": "Автор - Название",
    "Series folder, then number and title": "Папка серии, в ней номер и название",
    "war_and_peace.fb2 becomes war_and_peace.docx": "voyna_i_mir.fb2 станет voyna_i_mir.docx",
    "For example: {example}": "Например: {example}",
    "Window language:": "Язык окна:",
    "These settings apply to the next conversion.": "Настройки действуют при следующем преобразовании.",
    "Close": "Закрыть",
    # other windows and dialogs
    "{title} – Readme": "{title} – Описание",
    "Cannot open the Readme: {error}": "Не удаётся открыть описание: {error}",
    "About {title}": "О программе {title}",
    "Choose one or more FB2 files": "Выберите один или несколько файлов FB2",
    "FictionBook files": "Книги FictionBook",
    "All files": "Все файлы",
    "Choose a folder with FB2 books (subfolders are included)":
        "Выберите папку с книгами FB2 (вложенные папки тоже)",
    "Choose the folder for the results": "Выберите папку для результатов",
    "Save as": "Сохранить как",
    "{count} files: ": "Файлов {count}: ",
    "{format} document": "Документ {format}",
    # status line
    "Ready.": "Готово к работе.",
    "Ready. The names of the results can be chosen in Settings.":
        "Готово к работе. Имена результатов выбираются в Настройках.",
    "Reading the books…": "Чтение книг…",
    "Converting…": "Преобразование…",
    "Converting book {number} of {total}…": "Преобразование книги {number} из {total}…",
    "Converting {total} books…": "Преобразование книг: {total}…",
    "Saved {path}": "Сохранено: {path}",
    "Saved {path} (see the notes)": "Сохранено: {path} (см. замечания)",
    "Conversion failed.": "Преобразование не удалось.",
    "Nothing was converted.": "Ничего не преобразовано.",
    "{done} converted, {kept} kept, {failed} failed.":
        "Преобразовано: {done}, оставлено: {kept}, не удалось: {failed}.",
    # messages
    "{format} needs the free program LibreOffice, which is not installed on this computer.\n\n"
    "Open the LibreOffice download page?":
        "Для формата {format} нужна бесплатная программа LibreOffice, а на этом компьютере "
        "она не установлена.\n\nОткрыть страницу загрузки LibreOffice?",
    "Choose an input file or folder first.": "Сначала выберите книгу или папку.",
    "{path}\n\nThis file already exists. Replace it?": "{path}\n\nТакой файл уже есть. Заменить его?",
    "No .fb2 or .zip files were found there.": "Там нет файлов .fb2 или .zip.",
    "{existing} of the {total} results already exist, for example:\n{path}\n\n"
    "Yes: replace them.\nNo: keep them and convert only the others.\nCancel: convert nothing.":
        "{existing} из {total} результатов уже есть, например:\n{path}\n\n"
        "Да: заменить их.\nНет: оставить их и преобразовать только остальные.\n"
        "Отмена: ничего не преобразовывать.",
    "1 book was converted.": "Преобразована 1 книга.",
    "{count} books were converted.": "Преобразовано книг: {count}.",
    "The first one: {path}": "Первая: {path}",
    "{count} of the results already existed and were kept.":
        "Уже были и оставлены без изменений: {count}.",
    "1 book could not be converted:": "Не удалось преобразовать 1 книгу:",
    "{count} books could not be converted:": "Не удалось преобразовать книг: {count}:",
    "The book was converted, with these notes:": "Книга преобразована, с такими замечаниями:",
    "…and {count} more.": "…и ещё {count}.",
}

# Messages from the converter, as (pattern, Russian replacement).
PICTURE_PROBLEMS = {
    "is inside a note, and pictures in footnotes are not supported, so it was left out.":
        "находится в примечании, а рисунки в сносках не поддерживаются, поэтому он пропущен.",
    "is missing from the book file, so it was left out.":
        "отсутствует в файле книги, поэтому он пропущен.",
    "is damaged or in an unknown format, so it was left out.":
        "повреждён или в неизвестном формате, поэтому он пропущен.",
    "is an SVG drawing, which cannot be converted, so it was left out.":
        "— это рисунок SVG, его нельзя преобразовать, поэтому он пропущен.",
    "is in a format that Word cannot show, so it was left out.":
        "в формате, который Word не показывает, поэтому он пропущен.",
    "is cut off in the book file; the part that is there is shown.":
        "обрезан в файле книги; показана сохранившаяся часть.",
    "is far too large (more than 80 million pixels), so it was left out for safety.":
        "слишком велик (больше 80 миллионов точек), поэтому пропущен ради безопасности.",
}
REPAIRS = [
    (r"the text was read as ([^\s;]+), not as ([^\s;]+) as the file claims",
     r"текст прочитан в кодировке \1, а не \2, как указано в файле"),
    (r"the file does not say its encoding; it was read as ([^\s;]+)",
     r"в файле не указана кодировка; он прочитан как \1"),
    (r"some unreadable characters were replaced", "нечитаемые символы заменены"),
    (r'(\d+) stray "&" sign\(s\) were kept as text', r'лишние знаки «&» оставлены как текст: \1'),
    (r"(\d+) web-page character code\(s\) such as &nbsp; were replaced",
     r"заменены коды символов веб-страниц, например &nbsp;: \1"),
    (r"(\d+) invisible control character\(s\) were removed", r"удалены невидимые служебные символы: \1"),
    (r"minor fixes", "мелкие исправления"),
]
ERRORS = [
    (r"(.+) output needs LibreOffice, which was not found\. It is free: (\S+)",
     r"Для формата \1 нужна программа LibreOffice, а она не найдена. Она бесплатная: \2"),
    (r"Cannot read (.+?): (.*)", r"Не удаётся прочитать \1: \2"),
    (r"(.+) is not a valid FB2 file: (.*)", r"\1 — неправильный файл FB2: \2"),
    (r"(.+) is nested too deeply to convert\.", r"\1: слишком глубокая вложенность, преобразовать нельзя."),
    (r"The output file must not be the input file\.", "Результат не может быть тем же файлом, что и книга."),
    (r"No \.fb2 file found inside (.+)", r"Внутри \1 нет файла .fb2"),
    (r"(.+) is too large to convert", r"\1: слишком большой файл, преобразовать нельзя"),
    (r"Unsupported output format (.+); use \.docx, \.rtf, \.pdf, \.epub or \.txt",
     r"Неподдерживаемый формат результата \1; используйте .docx, .rtf, .pdf, .epub или .txt"),
    (r"Some characters cannot be written in (\S+) \((\d+) different ones\) and became \"\?\"\. "
     r"Choose UTF-8 to keep every character\.",
     r"Некоторые символы нельзя записать в кодировке \1 (разных: \2), они заменены на «?». "
     r"Выберите UTF-8, чтобы сохранить все символы."),
    (r"LibreOffice failed: (.*)", r"Ошибка LibreOffice: \1"),
    (r"LibreOffice could not create the (\S+) file\. ?(.*)", r"LibreOffice не смог создать файл \1. \2"),
]

language = "en"


def tr(text, **fields):
    """text in the chosen language, with its {fields} filled in."""
    if language == "ru":
        text = RU.get(text, text)
    return text.format(**fields) if fields else text


def message(text):
    """A message from the converter, in the chosen language."""
    if language != "ru":
        return text
    m = re.fullmatch(r'Picture "(.*)" (.*)', text, re.S)
    if m:
        problem = m.group(2)
        return f"Рисунок «{m.group(1)}» {PICTURE_PROBLEMS.get(problem, problem)}"
    m = re.fullmatch(r"The book file had errors and was repaired: (.*)\.", text, re.S)
    if m:
        fixes = m.group(1)
        for pattern, ru in REPAIRS:
            fixes = re.sub(pattern, ru, fixes)
        return "В файле книги были ошибки, они исправлены: " + fixes + "."
    for pattern, ru in ERRORS:
        if re.fullmatch(pattern, text, re.S):
            return re.sub(pattern, ru, text, count=1, flags=re.S)
    return text


def settings_file():
    base = os.environ.get("APPDATA") or Path.home() / ".config"
    return Path(base) / "FB2Converter" / "settings.json"


def load_language():
    """The window language saved last time; English if none was saved."""
    global language
    try:
        saved = json.loads(settings_file().read_text(encoding="utf-8")).get("language")
    except (OSError, ValueError, AttributeError):
        saved = None
    language = saved if saved in LANGUAGES else "en"
    return language


def save_language(code):
    """Remember the window language for the next start; returns False if it could not be saved."""
    global language
    language = code
    path = settings_file()
    try:
        data = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
        if not isinstance(data, dict):
            data = {}
        data["language"] = code
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
        return True
    except (OSError, ValueError):
        return False
