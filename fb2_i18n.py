"""Russian texts for the window of fb2_gui, and the language setting.

English is the language of the source code; RU maps each English text to its Russian
version. Texts with {fields} are filled in after translation. Messages that come from the
converter (picture notes, repairs, errors) are translated by pattern in message().
"""
import json
import os
import re
import tempfile
from pathlib import Path

LANGUAGES = {"en": "English", "ru": "Русский"}

RU = {
    # main window and menus
    "Settings": "Настройки",
    "Help": "Справка",
    "Readme": "Руководство",
    "About": "О программе",
    "Input files:": "Входные файлы:",
    "Files…": "Файлы…",
    "Folder…": "Папка…",
    "Output format:": "Выходной формат:",
    "Output file:": "Выходной файл:",
    "Output folder:": "Выходная папка:",
    "Save as…": "Сохранить как…",
    "Choose…": "Выбрать…",
    "Convert": "Конвертировать",
    "Pages:": "Страницы:",
    "For example: 5-20 or 1, 3, 10-15. Count the pages from the first page of the file, whatever numbers are printed on them.":
        "Например: 5-20 или 1, 3, 10-15. Страницы считаются от первой страницы файла, какие бы номера на них ни были "
        "напечатаны.",
    # settings window
    "{title} – Settings": "{title} – Настройки",
    "Output file": "Выходной файл",
    "Levels in the table of contents:": "Уровней в оглавлении:",
    "Start on a new page:": "Начинать с новой страницы:",
    "Table of contents:": "Оглавление:",
    "Automatic": "Автоматически",
    "Always": "Всегда",
    "Automatic: an e-book gets a table of contents if it has at least three headings, a document only if it had one itself. "
    "Always: every file with headings gets one.":
        "Автоматически: в электронной книге оглавление создаётся, если в ней не меньше трёх заголовков, а в документе — только "
        "если оно было в нём самом. Всегда: оглавление создаётся в любом файле, где есть заголовки.",
    "All": "Все",
    "Never": "Никогда",
    "Each chapter": "Каждая глава",
    "Chapters and level-2 headings": "Главы и заголовки 2-го уровня",
    "Headings of levels 1 to 3": "Заголовки уровней 1–3",
    "Notes:": "Сноски:",
    "As in the file": "Как в файле",
    "At the foot of the page": "Внизу страницы",
    "All together at the end": "Все вместе в конце",
    "For DOCX, ODT, RTF and PDF files only: in the other formats, notes are always at the end. With \"As in the file\", the "
    "notes of e-books stand at the foot of the page.":
        "Только для файлов DOCX, ODT, RTF и PDF: в других форматах сноски всегда стоят в конце. При выборе «Как в файле» "
        "сноски электронных книг помещаются внизу страницы.",
    "Leave out pictures": "Не включать рисунки",
    "Leave out headers, footers and page numbers": "Не включать колонтитулы и номера страниц",
    "Leave out comments": "Не включать комментарии",
    "For DOCX, ODT, RTF and PDF files only: the other formats never have them.":
        "Только для файлов DOCX, ODT, RTF и PDF: в других форматах их не бывает.",
    "If this is not ticked, the deleted text is left out.":
        "Если галочка не стоит, удалённый текст не попадает в результат.",
    "Leave out the cover and the title page": "Не включать обложку и титульную страницу",
    "Make table-of-contents links blue and underlined": "Выделять ссылки в оглавлении синим цветом и подчёркиванием",
    "Add a page about the book: annotation, series, translator, publisher":
        "Добавить страницу о книге: аннотация, серия, переводчик, издательство",
    "Show the cover as the file thumbnail in Windows Explorer (DOCX only)":
        "Показывать обложку в виде миниатюры файла в Проводнике Windows (только DOCX)",
    "Keep text deleted with Track Changes, struck out (Word, ODT and RTF files)":
        "Сохранять зачёркнутым текст, удалённый в режиме исправлений (файлы Word, ODT и RTF)",
    "Keep colours, fonts and text sizes:": "Сохранять цвета, шрифты и размеры букв:",
    "In Word, ODT, RTF and PDF files": "В файлах Word, ODT, RTF и PDF",
    "In all files": "Во всех файлах",
    "A font or font size chosen on the Main tab is used instead of that of the file.":
        "Шрифт и размер, выбранные на вкладке «Основные», применяются вместо указанных в файле.",
    "Keep all spaces": "Сохранять все пробелы",
    "Keeps several spaces in a row and spaces at the start of a paragraph. No effect on web pages, EPUB, Kindle and PDF files.":
        "Сохраняет несколько пробелов подряд и пробелы в начале абзаца. Не действует для веб-страниц, книг EPUB и Kindle и "
        "файлов PDF.",
    "Remove spaces before punctuation marks": "Удалять пробелы перед знаками препинания",
    "Replace hyphens used as dashes with dashes": "Заменять дефисы, поставленные вместо тире, на тире",
    "Page and text": "Страница и текст",
    "Font:": "Шрифт:",
    "Font size:": "Размер шрифта:",
    "Margins:": "Поля:",
    "Paper size:": "Размер бумаги:",
    "Paper size and margins as in the document": "Размер бумаги и поля как в документе",
    "A paper size or margins chosen above are used instead of those of the document.":
        "Размер бумаги и поля, выбранные выше, применяются вместо указанных в документе.",
    "Standard (Calibri, headings Cambria)": "Стандартный (Calibri, заголовки Cambria)",
    "Standard (11)": "Стандартный (11)",
    "Narrow (1.5 cm)": "Узкие (1,5 см)",
    "Standard (2 cm)": "Стандартные (2 см)",
    "Normal (2 cm)": "Обычные (2 см)",
    "Wide (2.5 cm)": "Широкие (2,5 см)",
    "Very wide (3 cm)": "Очень широкие (3 см)",
    "Standard (A4)": "Стандартный (A4)",
    "A4 (21 × 29.7 cm)": "A4 (21 × 29,7 см)",
    "A5 (14.8 × 21 cm)": "A5 (14,8 × 21 см)",
    "B5 (17.6 × 25 cm)": "B5 (17,6 × 25 см)",
    "US Letter (21.6 × 27.9 cm)": "US Letter (21,6 × 27,9 см)",
    "Main": "Основные",
    "Advanced": "Дополнительные",
    "Input files": "Входные файлы",
    "Output files": "Выходные файлы",
    "Encoding of text files:": "Кодировка текстовых файлов:",
    "For FB2, TXT, HTML and Markdown files whose letters come out wrong.":
        "Для файлов FB2, TXT, HTML и Markdown, в которых буквы отображаются неправильно.",
    "Encoding": "Кодировка",
    "Preview…": "Просмотр…",
    "Preview of a text file": "Просмотр текстового файла",
    "File:": "Файл:",
    "Encoding:": "Кодировка:",
    "Other file…": "Другой файл…",
    "Choose a FB2, TXT, HTML or Markdown file.": "Выберите файл FB2, TXT, HTML или Markdown.",
    "The file starts with a byte order mark, so it is always read as {encoding}.":
        "Файл начинается с метки порядка байтов, поэтому его кодировка всегда {encoding}.",
    "Encoding found automatically: {encoding}.": "Кодировка определена автоматически: {encoding}.",
    "Encoding found automatically: {encoding}, but this is not certain.":
        "Кодировка определена автоматически: {encoding}, но, возможно, неверно.",
    "Characters that cannot be read in this encoding: {count}. They are shown as \ufffd.":
        "Символов, которые не удалось прочитать в этой кодировке: {count}. Вместо них показан знак \ufffd.",
    "Paragraphs and chapters in TXT files": "Абзацы и главы в файлах TXT",
    "A new paragraph begins with:": "Новый абзац начинается:",
    "Each line": "С каждой строки",
    "An empty line": "После пустой строки",
    "An indent": "С отступа",
    "Lines that begin a part:": "Строки, с которых начинается часть:",
    "Lines that begin a chapter:": "Строки, с которых начинается глава:",
    "For example: Day 1; Epilogue. If both boxes are empty, the headings are found automatically.":
        "Например: День 1; Эпилог. Если оба поля пусты, заголовки определяются автоматически.",
    "Language of the book:": "Язык книги:",
    "Choose it when the file states a wrong language: hyphenation, spell checking and dashes depend on it.":
        "Выберите язык, если в файле он указан неверно: от языка зависят переносы, проверка правописания и вид тире.",
    "English": "Английский",
    "Russian": "Русский",
    "Arabic": "Арабский",
    "Belarusian": "Белорусский",
    "Bulgarian": "Болгарский",
    "Chinese": "Китайский",
    "Czech": "Чешский",
    "Danish": "Датский",
    "Dutch": "Нидерландский",
    "Estonian": "Эстонский",
    "Finnish": "Финский",
    "French": "Французский",
    "German": "Немецкий",
    "Greek": "Греческий",
    "Hebrew": "Иврит",
    "Hungarian": "Венгерский",
    "Italian": "Итальянский",
    "Japanese": "Японский",
    "Kazakh": "Казахский",
    "Korean": "Корейский",
    "Latin": "Латинский",
    "Latvian": "Латышский",
    "Lithuanian": "Литовский",
    "Norwegian": "Норвежский",
    "Persian": "Персидский",
    "Polish": "Польский",
    "Portuguese": "Португальский",
    "Romanian": "Румынский",
    "Serbian": "Сербский",
    "Slovak": "Словацкий",
    "Spanish": "Испанский",
    "Swedish": "Шведский",
    "Turkish": "Турецкий",
    "Ukrainian": "Украинский",
    "Urdu": "Урду",
    "Make my own replacements in the text": "Выполнять мои замены в тексте",
    "My own replacements": "Мои замены",
    "The text on the left is replaced with the text on the right, from the first line to the last. Leave the right box "
    "empty to delete the text; a paragraph with nothing left in it is deleted too.":
        "Текст слева заменяется текстом справа, по порядку от первой строки к последней. Чтобы удалить текст, оставьте "
        "правое поле пустым; если в абзаце ничего не останется, он тоже будет удалён.",
    "Find": "Найти",
    "Replace with": "Заменить на",
    "Add a line": "Добавить строку",
    "Ignore the difference between capital and small letters": "Не различать прописные и строчные буквы",
    "Find whole words only": "Искать только слова целиком",
    "The texts on the left are regular expressions (for experts)":
        "Слева введены регулярные выражения (для опытных пользователей)",
    "There is a mistake in the regular expression in line {line}.": "Ошибка в регулярном выражении в строке {line}.",
    "There is a mistake in the regular expression in line {line} of your own replacements.\n\nCorrect it in Settings, on "
    "the Advanced tab, or turn the replacements off there.":
        "Ошибка в регулярном выражении в строке {line} списка ваших замен.\n\nИсправьте её в настройках, на вкладке "
        "«Дополнительные», или отключите там замены.",
    "Replacements made: {count}": "Выполнено замен: {count}",
    "Automatic (recommended)": "Автоматически (рекомендуется)",
    "UTF-16 LE": "UTF-16 LE",
    "UTF-16 BE": "UTF-16 BE",
    "Windows-1251 (Cyrillic)": "Windows-1251 (кириллица)",
    "KOI8-R (Russian)": "KOI8-R (русский)",
    "KOI8-U (Ukrainian)": "KOI8-U (украинский)",
    "DOS 866 (Cyrillic)": "DOS 866 (кириллица)",
    "ISO 8859-5 (Cyrillic)": "ISO 8859-5 (кириллица)",
    "Mac Cyrillic": "Mac (кириллица)",
    "Windows-1252 (Western European)": "Windows-1252 (западноевропейские языки)",
    "DOS 850 (Western European)": "DOS 850 (западноевропейские языки)",
    "Windows-1250 (Central European)": "Windows-1250 (центральноевропейские языки)",
    "ISO 8859-2 (Central European)": "ISO 8859-2 (центральноевропейские языки)",
    "DOS 852 (Central European)": "DOS 852 (центральноевропейские языки)",
    "Windows-1257 (Baltic)": "Windows-1257 (балтийские языки)",
    "Windows-1253 (Greek)": "Windows-1253 (греческий)",
    "Windows-1254 (Turkish)": "Windows-1254 (турецкий)",
    "Windows-1255 (Hebrew)": "Windows-1255 (иврит)",
    "ISO 8859-8 (Hebrew)": "ISO 8859-8 (иврит)",
    "Windows-1256 (Arabic, Persian)": "Windows-1256 (арабский, персидский)",
    "Windows-1258 (Vietnamese)": "Windows-1258 (вьетнамский)",
    "Shift JIS (Japanese)": "Shift JIS (японский)",
    "EUC-JP (Japanese)": "EUC-JP (японский)",
    "GB18030, GBK (Simplified Chinese)": "GB18030, GBK (упрощённый китайский)",
    "Big5 (Traditional Chinese)": "Big5 (традиционный китайский)",
    "EUC-KR (Korean)": "EUC-KR (корейский)",
    "Only {format} files were found there, so there is nothing to convert.":
        "Найдены только файлы {format}, поэтому конвертировать нечего.",
    "Folders and many files": "Папки и группы файлов",
    "Include subfolders": "Включать вложенные папки",
    "Keep the folder structure in the output folder": "Сохранять структуру папок в выходной папке",
    "Largest number of files at once:": "Наибольшее число файлов за один раз:",
    "from 1 to {most}": "от 1 до {most}",
    "Make RTF files with:": "Чем создавать RTF:",
    "Make PDF files with:": "Чем создавать PDF:",
    "Make EPUB files with:": "Чем создавать EPUB:",
    "TXT file encoding:": "Кодировка файлов TXT:",
    "Reduce very large pictures:": "Уменьшать очень большие рисунки:",
    "To 2500 pixels": "До 2500 пикселей",
    "To 1700 pixels": "До 1700 пикселей",
    "To 1200 pixels": "До 1200 пикселей",
    "2500 pixels are enough for large tablets and printing, 1700 for e-readers, 1200 for phones. You can also type your "
    "own number for the longer side, from {least} to {most}.":
        "Для больших планшетов и печати достаточно 2500 пикселей, для устройств для чтения — 1700, для телефонов — 1200. "
        "Можно ввести и своё число от {least} до {most}: это длина большей стороны рисунка.",
    "Type a number from {least} to {most}. The previous choice has been kept.":
        "Введите число от {least} до {most}. Пока остаётся прежний выбор.",
    "Comics (CBZ) as PDF: pages the size of the pictures, without margins":
        "Комиксы (CBZ) в PDF: страницы по размеру рисунков, без полей",
    "EPUB line spacing:": "Межстрочный интервал EPUB:",
    "Standard": "Стандартный",
    "1.5": "1,5",
    "Double": "Двойной",
    "Let the e-book reader decide": "По выбору программы для чтения",
    "LibreOffice": "LibreOffice",
    "Konvertum": "Konvertum",
    "UTF-8 (recommended)": "UTF-8 (рекомендуется)",
    "UTF-8 with BOM": "UTF-8 с BOM",
    "UTF-8 with BOM is meant for older Windows programs, Windows-1251 for older e-book readers.":
        "Кодировка UTF-8 с BOM нужна старым программам Windows, а Windows-1251 — старым программам для чтения электронных книг.",
    "KOI8-R (legacy Russian encoding)": "KOI8-R (устаревшая русская кодировка)",
    "UTF-16": "UTF-16",
    "LibreOffice is chosen in Settings for making EPUB files, but it is not installed on this "
    "computer.\n\nMake them with Konvertum instead?":
        "В настройках для создания файлов EPUB выбран LibreOffice, но на этом компьютере он не установлен.\n\n"
        "Создавать их с помощью Konvertum?",
    "LibreOffice is chosen in Settings for making PDF files, but it is not installed on this "
    "computer.\n\nMake them with Konvertum instead?":
        "В настройках для создания файлов PDF выбран LibreOffice, но на этом компьютере он не установлен.\n\n"
        "Создавать их с помощью Konvertum?",
    "LibreOffice is chosen in Settings for making RTF files, but it is not installed on this "
    "computer.\n\nMake them with Konvertum instead?":
        "В настройках для создания файлов RTF выбран LibreOffice, но на этом компьютере он не установлен.\n\n"
        "Создавать их с помощью Konvertum?",
    "When converting many files at once": "При конвертировании сразу нескольких файлов",
    "Files to look for:": "Какие файлы искать:",
    "Web pages": "Веб-страницы",
    "Text": "Текст",
    "Comics (CBZ)": "Комиксы (CBZ)",
    "File names:": "Названия файлов:",
    "Same base name as the input file": "Такое же имя, как у входного файла",
    "Author folder, then the title": "Папка автора, внутри название книги",
    "Author - Title": "Автор - Название",
    "Series folder, then number and title": "Папка серии, внутри номер и название книги",
    "My own": "Своё название",
    "Author": "Автор",
    "Last name": "Фамилия",
    "First name": "Имя",
    "Title": "Название",
    "Series": "Серия",
    "Number in the series": "Номер в серии",
    "Original name": "Исходное имя",
    "New folder": "Новая папка",
    "Change…": "Изменить…",
    "Names of the output files": "Названия выходных файлов",
    "Click a button to add a detail of the book, or × to take it out. Between the details you can type any text.":
        "Нажмите кнопку, чтобы добавить сведения о книге, или ×, чтобы убрать их. Между ними можно вписать любой "
        "текст.",
    "A detail that a book does not have is left out.": "Если каких-то сведений о книге нет, они пропускаются.",
    "Smith": "Иванов",
    "John": "Иван",
    "My book": "Моя книга",
    "My series": "Моя серия",
    "For example: {example}": "Например: {example}",
    "Language:": "Язык:",
    "Output formats shown:": "Показывать выходные форматы:",
    "Untick the formats you never use to hide them in the main window. At least two must stay ticked.":
        "Снимите галочки с форматов, которыми вы не пользуетесь, чтобы скрыть их в главном окне. Должно остаться не "
        "меньше двух.",
    "Interface": "Интерфейс",
    "Keep the settings": "Сохранять настройки",
    "Close": "Закрыть",
    "Restore the default settings?\n\nYour choices in Settings will be lost. The interface language and your list "
    "of replacements stay.":
        "Восстановить настройки по умолчанию?\n\nСделанный вами выбор в настройках будет потерян. Язык интерфейса и список "
        "ваших замен сохранятся.",
    "A conversion is still running. Close Konvertum anyway?\n\nFiles that are not finished will not be saved.":
        "Конвертация ещё не закончена. Всё равно закрыть Konvertum?\n\nНезаконченные файлы не будут сохранены.",
    "An unexpected error occurred, and the last action was not completed.\n\n{error}":
        "Произошла непредвиденная ошибка, и последнее действие не было завершено.\n\n{error}",
    "Restore default settings": "Восстановить настройки по умолчанию",
    "Version {version}, {date}": "Версия {version} от {date} г.",
    "A free converter for e-books and documents. It works with many formats, from FB2, EPUB and Kindle to Word and PDF, "
    "and has many settings. It needs neither the internet nor any other program.":
        "Бесплатный конвертер электронных книг и документов. Работает со многими форматами, от FB2, EPUB и Kindle до Word "
        "и PDF, и имеет множество настроек. Не требует ни интернета, ни других программ.",
    "Check for updates…": "Проверить обновления…",
    "All the rights belong to their owners": "Все права принадлежат их владельцам",
    "Checking for updates…": "Проверка обновлений…",
    "the computer is not connected to the internet, or GitHub cannot be reached":
        "компьютер не подключён к интернету, или GitHub недоступен",
    "GitHub did not answer in time": "GitHub не ответил вовремя",
    "the connection to GitHub could not be checked as secure":
        "не удалось убедиться, что соединение с GitHub безопасно",
    "GitHub's answer was not understood": "GitHub прислал непонятный ответ",
    "GitHub's answer was too long": "ответ GitHub слишком длинный",
    "the curl program was not found": "не найдена программа curl",
    "GitHub did not give the version number; please try again later":
        "GitHub не сообщил номер версии; попробуйте позже",
    "GitHub could not be reached to check for updates ({error}). Open the download page in your browser?":
        "Не удалось проверить обновления на GitHub ({error}). Открыть страницу загрузки в браузере?",
    "Version {latest} is available; you have {version}. Open the download page in your browser?":
        "Доступна версия {latest}; у вас версия {version}. Открыть страницу загрузки в браузере?",
    "You have the latest version, {version}.": "У вас последняя версия — {version}.",
    # other windows and dialogs
    "{title} – Readme": "{title} – Руководство",
    "Cannot open the Readme: {error}": "Не удаётся открыть руководство: {error}",
    "About {title}": "О программе {title}",
    "Choose one or more books or documents": "Выберите один или несколько файлов",
    "FictionBook files": "Книги FictionBook",
    "All books and documents": "Все книги и документы",
    "Kinds ticked in Settings": "Виды файлов, отмеченные в настройках",
    "Web pages": "Веб-страницы",
    "Markdown files": "Файлы Markdown",
    "Text files": "Текстовые файлы",
    "RTF files": "Файлы RTF",
    "Comic books": "Комиксы",
    "PDF files": "Файлы PDF",
    "Ready. A PDF file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, TXT, HTML or Markdown file.":
        "Готово к работе. Файл PDF можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, RTF, TXT, HTML "
        "или Markdown.",
    "Ready. A comic book can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Комикс можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, RTF, PDF, TXT, "
        "HTML или Markdown.",
    "FB3 books": "Книги FB3",
    "Ready. An FB3 book can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Книгу FB3 можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, RTF, PDF, TXT, "
        "HTML или Markdown.",
    "EPUB books": "Книги EPUB",
    "Kindle books": "Книги Kindle",
    "Ready. A Kindle book can become an FB2, EPUB or Kobo book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Книгу Kindle можно конвертировать в книгу FB2, EPUB или Kobo либо в файл DOCX, ODT, RTF, PDF, "
        "TXT, HTML или Markdown.",
    "Ready. An EPUB book can become an FB2, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Книгу EPUB можно конвертировать в книгу FB2, Kobo или Kindle либо в файл DOCX, ODT, RTF, PDF, TXT, HTML "
        "или Markdown.",
    "Word files": "Файлы Word",
    "Ready. A Kobo book can become an FB2, EPUB or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Книгу Kobo можно конвертировать в книгу FB2, EPUB или Kindle либо в файл DOCX, ODT, RTF, PDF, TXT, "
        "HTML или Markdown.",
    "Ready. A Word file can become an FB2, EPUB, Kobo or Kindle book or an ODT, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Файл Word можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл ODT, RTF, PDF, TXT, HTML "
        "или Markdown.",
    "Ready. A web page can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT or Markdown file.":
        "Готово к работе. Веб-страницу можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, RTF, PDF, "
        "TXT или Markdown.",
    "Ready. A Markdown file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT or HTML file.":
        "Готово к работе. Файл Markdown можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, RTF, PDF, "
        "TXT или HTML.",
    "Ready. A text file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, HTML or Markdown file.":
        "Готово к работе. Текстовый файл можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, RTF, PDF, "
        "HTML или Markdown.",
    "Ready. An RTF file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Файл RTF можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, PDF, TXT, HTML "
        "или Markdown.",
    "ODT files": "Файлы ODT",
    "Ready. An old Word document can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Старый документ Word можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, ODT, RTF, "
        "PDF, TXT, HTML или Markdown.",
    "Ready. An ODT file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, RTF, PDF, TXT, HTML or Markdown file.":
        "Готово к работе. Файл ODT можно конвертировать в книгу FB2, EPUB, Kobo или Kindle либо в файл DOCX, RTF, PDF, TXT, HTML "
        "или Markdown.",
    "FB2 book": "Книга FB2",
    "All files": "Все файлы",
    "Choose a folder with books or documents (without its subfolders)":
        "Выберите папку с книгами или документами (без вложенных папок)",
    "Choose a folder with books or documents (subfolders are included)":
        "Выберите папку с книгами или документами (вложенные папки тоже учитываются)",
    "Choose the folder for the output files": "Выберите папку для выходных файлов",
    "Save as": "Сохранить как",
    "{count} files: ": "Файлы ({count}): ",
    "{format} document": "Документ {format}",
    "Markdown text": "Текст Markdown",
    # status line
    "Ready.": "Готово к работе.",
    "Ready. The names of the output files can be chosen in Settings.":
        "Готово к работе. Названия выходных файлов можно выбрать в настройках.",
    "Reading input files…": "Чтение входных файлов…",
    "Converting…": "Конвертирование…",
    "Converting file {number} of {total}…": "Конвертирование файла {number} из {total}…",
    "Converting {total} files…": "Конвертирование файлов: {total}…",
    "Saved {path}": "Сохранено: {path}",
    "Saved {path} (see the notes)": "Сохранено: {path} (см. замечания)",
    "Saved {path} (some text is missing)": "Сохранено: {path} (часть текста пропала)",
    "Conversion failed.": "Конвертирование не удалось.",
    "Nothing was converted.": "Ничего не конвертировано.",
    "Cancelling…": "Отмена…",
    "Stopping…": "Остановка…",
    "{name} is already being saved…": "Файл {name} уже сохраняется…",
    "Still converting {name}…": "Файл {name} ещё конвертируется…",
    "Cancelled. Nothing was saved.": "Отменено. Ничего не сохранено.",
    "Cancelled: {done} converted, {kept} skipped, {failed} failed, {left} left unprocessed.":
        "Отменено. Конвертировано: {done}, пропущено: {kept}, не удалось: {failed}, осталось необработанных: {left}.",
    "The conversion was cancelled. Files left unprocessed: {count}.":
        "Конвертирование отменено. Осталось необработанных файлов: {count}.",
    "{done} converted, {kept} skipped, {failed} failed.":
        "Конвертировано: {done}, пропущено: {kept}, не удалось: {failed}.",
    "{done} converted, {kept} skipped, {failed} failed, {stopped} stopped.":
        "Конвертировано: {done}, пропущено: {kept}, не удалось: {failed}, остановлено: {stopped}.",
    # messages
    "{name} has been converting for {minutes} min. This is much longer than usual for a file of this kind and size.":
        "Файл {name} конвертируется уже {minutes} мин. Это намного дольше, чем обычно нужно для файла такого вида и размера.",
    "The file may be unusually difficult, or something may be wrong with it. If you stop, no result is saved for "
    "this file.":
        "Возможно, файл необычно сложный или с ним что-то не так. Если остановить конвертирование этого "
        "файла, результат не сохранится.",
    "The other files are being converted meanwhile.": "Остальные файлы тем временем конвертируются.",
    "Keep waiting": "Подождать ещё",
    "Stop": "Остановить",
    "Stop this file": "Остановить этот файл",
    "You stopped 1 file that took too long:": "Вы остановили 1 файл, который конвертировался слишком долго:",
    "You stopped {count} files that took too long:":
        "Вы остановили файлы, которые конвертировались слишком долго ({count}):",
    "The conversion could not be stopped completely. It continues in the background without saving anything and ends "
    "when you close Konvertum.":
        "Полностью остановить конвертирование не удалось. Оно продолжается в фоновом режиме, но ничего не сохранит и "
        "прекратится, когда вы закроете Konvertum.",
    "{format} needs the free program LibreOffice, which is not installed on this computer.\n\n"
    "Open the LibreOffice download page?":
        "Для формата {format} нужна бесплатная программа LibreOffice, а на этом компьютере "
        "она не установлена.\n\nОткрыть страницу загрузки LibreOffice?",
    "Choose an input file or folder first.": "Сначала выберите входной файл или папку.",
    "{path}\n\nThis file or folder was not found.": "{path}\n\nТакой файл или папка не найдены.",
    "{path}\n\nThis is a file. Choose a folder for the output files.":
        "{path}\n\nЭто файл. Выберите папку для выходных файлов.",
    "{name}\n\nWindows does not allow this character in names: {sign}":
        "{name}\n\nWindows не допускает в именах такой знак: {sign}",
    "{name}\n\nWindows does not allow this name. Choose another one.":
        "{name}\n\nWindows не допускает такого имени. Выберите другое.",
    "{name}\n\nThis name is too long. Choose a shorter one.": "{name}\n\nЭто имя слишком длинное. Выберите имя короче.",
    "Line {line} is not used: its left box holds no text.":
        "Строка {line} не используется: в её левом поле нет текста.",
    "{path}\n\nThis file already exists. Replace it?": "{path}\n\nТакой файл уже есть. Заменить его?",
    "No .fb2 or .zip files were found there.": "Файлы .fb2 и .zip не найдены.",
    "No files of the kinds ticked in Settings were found there.":
        "Файлы тех видов, которые отмечены в настройках, не найдены.",
    "Subfolders were not searched. They can be included in Settings, on the Advanced tab.":
        "Во вложенных папках поиск не выполнялся. Включить их можно в настройках, на вкладке «Дополнительные».",
    "More than {limit} files were found, so nothing was converted.\n\nChoose a smaller folder or fewer kinds of files. "
    "The largest number of files at once can be changed in Settings, on the Advanced tab.":
        "Число найденных файлов больше {limit}, поэтому ничего не конвертировано.\n\nВыберите папку, в которой "
        "меньше файлов, или отметьте меньше видов файлов. Наибольшее число файлов за один раз можно изменить в "
        "настройках, на вкладке «Дополнительные».",
    "Files found in the folder and its subfolders: {count}": "Найдено файлов в папке и вложенных папках: {count}",
    "Files found in the folder, without its subfolders: {count}": "Найдено файлов в папке, без вложенных папок: {count}",
    "Files already in {format} format, left unchanged: {count}":
        "Файлов уже в формате {format} (они останутся без изменений): {count}",
    "Files and folders that could not be opened and are left out: {count}":
        "Файлов и папок, которые не удалось открыть (они пропущены): {count}",
    "Convert them to {format}?": "Конвертировать их в {format}?",
    "{existing} of the {total} output files already exist, for example:\n{path}\n\n"
    "Yes: replace them.\nNo: keep them and convert only the others.\nCancel: convert nothing.":
        "Уже существующих выходных файлов: {existing} из {total}, например:\n{path}\n\nДа: заменить их.\nНет: "
        "оставить их и конвертировать только остальные.\nОтмена: ничего не конвертировать.",
    "1 file was converted.": "Конвертирован 1 файл.",
    "{count} files were converted.": "Конвертировано файлов: {count}.",
    "The first one: {path}": "Первый: {path}",
    "{count} existing output files were left unchanged.":
        "Уже существовавшие выходные файлы оставлены без изменений: {count}.",
    "1 file could not be converted:": "Не удалось конвертировать 1 файл:",
    "{count} files could not be converted:": "Не удалось конвертировать файлы ({count}):",
    "Saved {path} (only pictures of the pages, no text)": "Сохранено: {path} (только изображения страниц, без текста)",
    "Warning: the result has no text, only pictures of the pages.":
        "Внимание! В результате нет текста, только изображения страниц.",
    "Warning: these files have no text in the result, only pictures of the pages (scans or drawn text):":
        "Внимание! Эти файлы сохранены только как изображения страниц, без текста (это сканы или файлы с нарисованным текстом):",
    "Other files with only pictures of the pages: {count}.": "Другие файлы, сохранённые только как изображения страниц: {count}.",
    "The file was converted, with these notes:": "Файл конвертирован. Замечания:",
    "…and {count} more.": "…и ещё {count}.",
    "The file was converted, but some text is missing:": "Файл конвертирован, но часть текста пропала:",
    "Text is also missing in {count} more places.": "Есть и другие места, где пропал текст: {count}.",
    "Other notes:": "Другие замечания:",
    "Some text is missing in 1 file:": "Часть текста пропала в 1 файле:",
    "Some text is missing in {count} files:": "Часть текста пропала в нескольких файлах ({count}):",
    "Text is also missing in {count} more files.": "Есть и другие файлы, где пропал текст: {count}.",
    "Notes about the converted files:": "Замечания о конвертированных файлах:",
    "Files with notes that are not shown here: {count}.": "Файлы с замечаниями, которые здесь не показаны: {count}.",
    "(+{count} more)": "(и ещё замечаний: {count})",
    "Yes": "Да",
    "No": "Нет",
    "Cancel": "Отмена",
    "{name} is protected with a password. Enter the password to convert the file. Konvertum does not save the password.":
        "Файл {name} защищён паролем. Чтобы конвертировать его, введите пароль. Пароль не сохраняется.",
    "Wrong password. Try again.": "Неверный пароль. Попробуйте ещё раз.",
    "OK": "ОК",
}

# Messages from the converter, as (pattern, Russian replacement).
PICTURE_PROBLEMS = {
    "is missing from the book file, so it was left out.":
        "отсутствует в файле книги, поэтому он пропущен.",
    "is damaged or in an unknown format, so it was left out.":
        "повреждён или имеет неизвестный формат, поэтому он пропущен.",
    "is a drawing that is damaged or empty, so it was left out.":
        "повреждён или пуст, поэтому он пропущен.",
    "is a drawing with far too many parts, so it was left out for safety.":
        "состоит из слишком большого числа элементов, поэтому пропущен из соображений безопасности.",
    "has text, but no font was found on this computer, so it was left out.":
        "содержит текст, но на этом компьютере не найдено ни одного шрифта, поэтому он пропущен.",
    "is an EMF+ drawing of a kind that cannot be converted, so it was left out.":
        "сохранён в такой разновидности формата EMF+, которую нельзя конвертировать, поэтому он пропущен.",
    "is in a format that Word cannot show, so it was left out.":
        "имеет формат, который Word не поддерживает, поэтому он пропущен.",
    "is not stored in the book, so it was left out.":
        "не хранится в книге, поэтому он пропущен.",
    "is not stored in the Word file, so it was left out.":
        "не хранится в файле Word, поэтому он пропущен.",
    "is cut off in the book file; the part that is there is shown.":
        "обрезан в файле книги; показана сохранившаяся часть.",
    "is far too large (more than 80 million pixels), so it was left out for safety.":
        "слишком велик (больше 80 миллионов пикселей), поэтому пропущен из соображений безопасности.",
    "unpacks to far more than its size, so it was left out for safety.":
        "при распаковке становится во много раз больше, поэтому пропущен из соображений безопасности.",
}
REPAIRS = [
    (r"the text was read as ([^\s;]+), not as ([^\s;]+) as the file claims",
     r"текст прочитан в кодировке \1, а не \2, как указано в файле"),
    (r"the file does not say its encoding; it was read as ([^\s;]+)",
     r"в файле не указана кодировка; он прочитан в кодировке \1"),
    (r"some unreadable characters were replaced", "нечитаемые символы заменены"),
    (r'(\d+) stray "&" sign\(s\) were kept as text', r'лишние знаки «&» оставлены как текст: \1'),
    (r"(\d+) web-page character code\(s\) such as &nbsp; were replaced",
     r"заменены коды символов веб-страниц, например &nbsp;: \1"),
    (r"(\d+) invisible control character\(s\) were removed", r"удалены невидимые служебные символы: \1"),
    (r"minor fixes", "мелкие исправления"),
]
FILE_PROBLEMS = {
    "it is open in another program (for example Word). Close it there and convert again.":
        "файл открыт в другой программе (например, в Word). Закройте его и повторите конвертирование.",
    "the folder path and the name together are too long for Windows. Choose a shorter name or folder.":
        "путь к папке вместе с именем файла слишком длинный для Windows. Выберите более короткое имя или другую "
        "папку.",
    "the folder is kept by a cloud service (such as OneDrive) that is not running or not reachable.":
        "папка хранится в облачной службе (например, OneDrive), которая не запущена или недоступна.",
    "the disk is full.": "диск заполнен.",
    "access was refused (the folder may be read-only or protected, or the file may be open in another program).":
        "доступ запрещён (возможно, папка защищена или доступна только для чтения либо файл открыт в другой "
        "программе).",
    "the finished file disappeared before it got its name. An antivirus program may have removed it.":
        "готовый файл исчез, прежде чем получил своё имя. Возможно, его удалила антивирусная программа.",
    "the disk or folder can only be read, not written.": "диск или папка доступны только для чтения.",
}

ERRORS = [
    (r"Paragraphs, headings and notes were determined from the appearance of the pages, because the PDF file does not "
     r"mark them\. Please check the result\.",
     "Абзацы, заголовки и сноски определены по виду страниц, потому что в файле PDF они не отмечены. Пожалуйста, "
     "проверьте результат."),
    (r"The PDF file marks its headings, paragraphs or tables, and these marks were used\. The rest was determined from the "
     r"appearance of the pages\. Please check the result\.",
     "В самом файле PDF размечены заголовки, абзацы или таблицы, и эта разметка использована. Всё остальное определено "
     "по виду страниц. Пожалуйста, проверьте результат."),
    (r"Pictures repeated at the edge of the pages were left out: (\d+)\.", r"Рисунки, повторяющиеся на полях страниц, пропущены: \1."),
    (r"Page numbers and repeated page headers were left out\.", "Номера страниц и повторяющиеся колонтитулы пропущены."),
    (r"The creators of this PDF file do not allow it to be copied\. Use the result only as they permit\.",
     "Создатели этого файла PDF отметили, что копировать его нельзя. Используйте результат только так, как они "
     "разрешают."),
    (r"The fonts, colours and layout of this PDF file could not be kept\.",
     "Сохранить шрифты, цвета и расположение текста из этого файла PDF не удалось."),
    (r"The printed table of contents was left out\.", "Напечатанное оглавление пропущено."),
    (r"The file does not say which letters are on (\d+) page\(s\), so these pages are kept as pictures: (.+)\.",
     r"В файле не указано, каким буквам соответствуют знаки на некоторых страницах (всего: \1), поэтому эти страницы "
     r"сохранены как рисунки: \2."),
    (r"(\d+) letter\(s\) could not be identified and are shown as \ufffd\.",
     "Букв, которые не удалось определить: \\1; они показаны знаком \ufffd."),
    (r"(\d+) page\(s\) are only pictures \(scans\) and are kept as pictures\.",
     r"Страниц, которые состоят только из рисунка (сканов): \1; они сохранены как рисунки."),
    (r"This PDF file is a scan: it holds only pictures of its pages and no text\. The pages are kept as pictures \((\d+)\), and "
     r"their text cannot be edited, searched or copied\. That would need text recognition \(OCR\), which Konvertum does not do\.",
     r"Этот файл PDF — скан: в нём есть только изображения страниц, а текста нет. Страницы сохранены как изображения (всего: \1), "
     r"поэтому текст на них нельзя изменить, найти или скопировать. Для этого нужно распознавание текста (OCR), которого в "
     r"Konvertum нет."),
    (r"This PDF file holds no letters: its text is only drawn as shapes\. The pages are kept as pictures \((\d+)\), and "
     r"their text cannot be edited, searched or copied\. That would need text recognition \(OCR\), which Konvertum does not do\.",
     r"В этом файле PDF нет букв: текст в нём только нарисован в виде контуров. Страницы сохранены как изображения (всего: \1), "
     r"поэтому текст на них нельзя изменить, найти или скопировать. Для этого нужно распознавание текста (OCR), которого в "
     r"Konvertum нет."),
    (r"(.+) holds only pictures of its pages and no text, so it cannot be saved as TXT\. In the other formats, the pages are kept "
     r"as pictures\.",
     r"\1 содержит только изображения страниц, без текста, поэтому сохранить его в формате TXT нельзя. В других форматах "
     r"страницы сохраняются как изображения."),
    (r"Page\(s\) whose text is drawn as shapes and not stored as letters are kept as pictures: (.+)\.",
     r"Страницы, на которых текст не набран буквами, а нарисован в виде контуров, сохранены как изображения: \1."),
    (r"Page\(s\) with some text that is drawn as shapes and not stored as letters; it is kept as pictures: (.+)\.",
     r"Страницы, на которых часть текста не набрана буквами, а нарисована в виде контуров (эта часть сохранена как изображения): \1."),
    (r"Files attached to the PDF file were left out: (\d+)\.",
     r"Файлы, приложенные к документу PDF, пропущены: \1."),
    (r"(\d+) page\(s\) are scans with recognised text, which may contain mistakes\.",
     r"Страниц-сканов с распознанным текстом: \1; в тексте могут быть ошибки."),
    (r"(\d+) table\(s\) could not be read and are kept as pictures\.",
     r"Таблицы, которые не удалось прочитать, сохранены как рисунки: \1."),
    (r"(\d+) formula\(s\) are kept as pictures\.", r"Формулы сохранены как рисунки: \1."),
    (r"(\d+) sign\(s\) could not be identified and are shown as \ufffd\.",
     "Знаков, которые не удалось определить: \\1; они показаны знаком \ufffd."),
    (r"Page\(s\) with too many drawn parts to read them all, so pictures or drawings may be missing: (.+)\.",
     r"Страницы, на которых слишком много графических элементов (часть рисунков или чертежей могла пропасть): \1."),
    (r"Page\(s\) with too many links to keep them all: (.+)\.",
     r"Страницы, на которых слишком много ссылок (сохранены не все): \1."),
    (r"Page\(s\) with too many comments, marks or form fields to keep them all: (.+)\.",
     r"Страницы, на которых слишком много комментариев, пометок или полей формы (сохранены не все): \1."),
    (r"On this computer, the memory used for reading this PDF file could not be limited\.",
     "На этом компьютере не удалось ограничить память, которую может занять чтение этого файла PDF."),
    (r"(\d+) letter\(s\) of text written sideways were left out\.",
     r"Пропущен текст, повёрнутый набок (букв: \1)."),
    (r"Damaged page\(s\) could not be read: (.+)\.", r"Не удалось прочитать повреждённые страницы: \1."),
    (r"(.+) holds only pictures of its pages \(a scan\) and no text, so there is nothing to convert\. Reading such pages "
     r"needs text recognition \(OCR\), which Konvertum does not do\.",
     r"\1 содержит только изображения страниц (скан), без текста, поэтому конвертировать нечего. Для таких страниц нужно "
     r"распознавание текста (OCR), которого в Konvertum нет."),
    (r"(.+) is protected with a password, so it cannot be converted\.", r"\1 защищён паролем, поэтому конвертировать его нельзя."),
    (r"(.+) is protected with a password, and the password given is not right\.", r"\1 защищён паролем, а указанный пароль неверный."),
    (r"The PDF file is damaged: some of its text or pictures may be missing\.",
     r"Файл PDF повреждён: часть текста или рисунков может отсутствовать."),
    (r"(.+) is not a PDF file\.", r"\1 — это не файл PDF."),
    (r"(.+) is not a valid PDF file or is damaged\.", r"\1 — повреждённый или некорректный файл PDF."),
    (r"(.+) could not be read: it is damaged or needs too much memory\.",
     r"\1 не удалось прочитать: файл повреждён или требует слишком много памяти."),
    (r"(.+) needs too much memory to read, so it was refused for safety\.",
     r"\1 требует слишком много памяти, поэтому он отклонён из соображений безопасности."),
    (r"(.+) has (\d+) pages, more than can be converted \((\d+)\)\.",
     r"\1: слишком много страниц (\2), конвертировать можно не больше \3."),
    (r'These pages cannot be understood: "(.*)"\. Type them like this: 5-20 or 1, 3, 10-15\.',
     r"Не удалось понять, какие страницы нужны: «\1». Укажите их, например, так: 5-20 или 1, 3, 10-15."),
    (r"There is no page 0: the first page of the file is page 1\.",
     "Страницы 0 нет: первая страница файла имеет номер 1."),
    (r"The pages (\d+)-(\d+) are in the wrong order\. Did you mean (\S+)\?",
     r"Страницы \1-\2 указаны в обратном порядке. Может быть, нужны страницы \3?"),
    (r"(.+) has (\d+) page\(s\)\. It has no page\(s\) (.+)\.",
     r"\1: в файле нет указанных страниц (\3). Всего страниц в нём: \2."),
    (r"(.+) has a page with (\d+) letters, too many to convert\.",
     r"\1: на одной из страниц слишком много букв (\2), конвертировать нельзя."),
    (r"(.+) output needs LibreOffice, which was not found\. It is free: (\S+) Or let this program make the "
     r"\S+ file itself: (--\S+ builtin) \(in the interface: Settings\)\.",
     r"Для формата \1 нужна программа LibreOffice, а она не найдена. Её можно скачать бесплатно: \2 Кроме того, эта "
     r"программа может создать файл \1 сама: \3 (в интерфейсе: «Настройки»)."),
    (r"(.+) output needs LibreOffice, which was not found\. It is free: (\S+)",
     r"Для формата \1 нужна программа LibreOffice, а она не найдена. Её можно скачать бесплатно: \2"),
    (r"The document has (\d+) comment\(s\) in the margin\. They were left out\.",
     r"В документе есть комментарии на полях (\1). Они пропущены."),
    (r"The document has too many comments in the margin\. Comments left out: (\d+)\.",
     r"В документе слишком много комментариев на полях. Пропущено комментариев: \1."),
    (r"The document has too many different headers and footers\. The result has those of its first parts, and the rest of "
     r"the pages have the last of these\.",
     "В документе слишком много разных колонтитулов. В готовом файле сохранены колонтитулы первых разделов, а на "
     "остальных страницах повторяются последние из них."),
    (r"The header or footer of the document is too tall for the page, so only its first lines were kept\.",
     "Колонтитул документа слишком высок для страницы, поэтому сохранены только его первые строки."),
    (r"(\d+) formula\(s\) were written in one line of text, for example a/b for a fraction\. "
     r"Compare them with the original\.",
     r"Формулы записаны одной строкой текста, например дробь как a/b (таких формул: \1). Сравните их с оригиналом."),
    (r"Sound and video were left out: (\d+)\.", r"Пропущено звуковых записей и видео: \1."),
    (r"The recording of the book being read aloud was left out\.", "Аудиозапись чтения книги вслух пропущена."),
    (r"This document contains macros \(small programs\)\. They were left out\.",
     "Документ содержит макросы (небольшие программы). Они пропущены."),
    (r"the names of the files inside are damaged", "имена файлов внутри повреждены"),
    (r"the archive is damaged or packed in a way that cannot be read",
     "архив повреждён или упакован способом, который программа не может прочитать"),
    (r"Only the main text of the page was converted; other text around it was left out\.",
     "Конвертирован только основной текст страницы, остальной текст вокруг него пропущен."),
    (r"A part of the page is too large to be read, so some of its text may be missing\.",
     "Часть страницы слишком велика, её не удалось прочитать, поэтому часть текста могла пропасть."),
    (r"(\d+) character\(s\) could not be read as (.+?) and were replaced with the sign \ufffd\.",
     "Символов, которые не удалось прочитать в кодировке \\2: \\1; они заменены знаком \ufffd."),
    (r"(\d+) character\(s\) could not be read and were replaced with the sign \ufffd\.",
     "Символов, которые не удалось прочитать: \\1; они заменены знаком \ufffd."),
    (r"The file was read as (.+?), but this is not certain\. If the letters look wrong, choose the file's encoding "
     r"in Settings, on the Text files tab\.",
     r"Файл прочитан в кодировке \1, но кодировка могла быть определена неверно. Если буквы отображаются "
     r"неправильно, выберите кодировку файла в настройках (вкладка «Текстовые файлы»)."),
    (r"The regular expressions for the replacements take too long in this book\. Make them simpler, or turn them off in "
     r"Settings\.",
     "Замены с регулярными выражениями выполняются в этой книге слишком долго. Упростите выражения или отключите их в "
     "настройках."),
    (r"The replacements would make the text far too long\. Check in Settings that they do not write a long text for something "
     r"that is found very often\.",
     "Файл не конвертирован: после замен текст стал бы слишком длинным. Скорее всего, длинным текстом заменяется слово или "
     "знак, которые встречаются в файле очень часто. Исправьте список замен в настройках."),
    (r"The replacements could not be made: the regular expressions failed or need too much memory\.",
     "Не удалось выполнить замены: регулярные выражения вызвали ошибку или требуют слишком много памяти."),
    (r"The book was read as (.+?), as chosen in Settings, although the file says (.+?)\.",
     r"Книга прочитана в кодировке \1, как выбрано в настройках, хотя в файле указана \2."),
    (r'An unfinished conversion \(for example during a power cut\) left the folder "(.+)" in (.+)\. It may hold an '
     r'earlier version of a result: look inside, keep what you need, then delete the folder\.',
     r"После незавершённого конвертирования (например, из-за отключения питания) в \2 осталась папка «\1». В ней "
     r"может быть прежняя версия выходного файла: проверьте содержимое, сохраните нужное и удалите папку."),
    (r"Cannot read (.+?): (.*)", lambda m: f"Не удаётся прочитать {m.group(1)}: {FILE_PROBLEMS.get(m.group(2)) or message(m.group(2))}"),
    (r"(.+) lists too many files inside \(([\d,]+); at most ([\d,]+) can be read\), so it was not opened, "
     r"for safety",
     lambda m: f"{m.group(1)} содержит слишком много файлов ({ru_number(m.group(2))}; прочитать можно не больше "
               f"{ru_number(m.group(3))}), поэтому он отклонён из соображений безопасности"),
    (r"(.+) has too many elements \(paragraphs, italics, notes and the like: more than ([\d,]+)\), "
     r"so it was refused for safety\.",
     lambda m: f"{m.group(1)} содержит слишком много элементов (абзацев, выделений, сносок и т. п.: больше "
               f"{ru_number(m.group(2))}), поэтому он отклонён из соображений безопасности."),
    (r"(.+) has more than ([\d,]+) attributes in its tags, so it was refused for safety\.",
     lambda m: f"{m.group(1)} содержит в тегах больше {ru_number(m.group(2))} атрибутов, поэтому он отклонён "
               f"из соображений безопасности."),
    (r"(.+) has a tag with more than ([\d,]+) attributes, so it was refused for safety\.",
     lambda m: f"{m.group(1)} содержит тег, у которого больше {ru_number(m.group(2))} атрибутов, поэтому он отклонён "
               f"из соображений безопасности."),
    (r"(.+) inside (.+) unpacks to far more than its size, so it was refused for safety\.",
     r"\1 внутри \2 при распаковке становится во много раз больше, поэтому он отклонён из соображений безопасности."),
    (r"(.+) is not a valid FB2 file: the file declares XML entities, which FB2 books never use; "
     r"refused for safety",
     r"\1 отклонён из соображений безопасности: в файле объявлены сущности XML, которых в книгах FB2 не бывает"),
    (r"(.+): files of this type \((.+)\) cannot be converted\.",
     r"\1: файлы такого вида (\2) конвертировать нельзя."),
    (r"(.+) is not a valid FB2 file: (.*)", r"\1 — повреждённый файл FB2: \2"),
    (r"(.+) is nested too deeply to convert\.", r"\1: слишком глубокая вложенность, конвертировать нельзя."),
    (r"(.+) has a paragraph with too many marks such as \* or \[ \(more than ([\d,]+)\), so it was refused for safety\.",
     lambda m: f"{m.group(1)} содержит абзац со слишком большим числом знаков разметки, таких как * или [ (больше "
               f"{ru_number(m.group(2))}), поэтому он отклонён из соображений безопасности."),
    (r"(.+) is open in another program \(for example Word\)\. Close it there and convert again\.",
     r"Файл \1 открыт в другой программе (например, в Word). Закройте его и повторите конвертирование."),
    (r"(.+) could not be saved: (.*)", lambda m: f"Не удалось сохранить {m.group(1)}: {FILE_PROBLEMS.get(m.group(2), m.group(2))}"),
    (r"(.+) is the same file as another one on the disk \(a hard link\) and could not be replaced, so the result "
     r"was not saved\.",
     r"\1 — тот же файл, что и другой файл на диске (жёсткая ссылка), и заменить его не удалось, поэтому результат "
     r"не сохранён."),
    (r"(.+) is a link to another file and could not be replaced, so the result was not saved\.",
     r"\1 — ссылка на другой файл, и заменить её не удалось, поэтому результат не сохранён."),
    (r"The output file must not be the input file\.", "Выходной файл не может совпадать с входным файлом."),
    (r"No \.fb2 file found inside (.+)", r"Внутри \1 нет файла .fb2"),
    (r"(.+) holds several texts or web pages and no book\. Unpack the archive, then convert its files\.",
     r"В архиве \1 нет книги, но есть несколько текстов или веб-страниц. Распакуйте архив и конвертируйте файлы из него."),
    (r"(.+) inside (.+) is too large to convert",
     r"\1 внутри \2: слишком большой файл, конвертировать нельзя"),
    (r"(.+) could not be replaced, and its earlier contents could not be put back; they are kept in (.+)",
     r"Файл \1 не удалось заменить, а его прежнее содержимое не удалось вернуть; оно сохранено в \2"),
    (r"The book shows the same pictures so many times that the (.+) file would become far too large\. "
     r"Choose another format, such as DOCX or EPUB\.",
     r"Одни и те же рисунки повторяются в книге так часто, что файл \1 получился бы слишком большим. "
     r"Выберите другой формат, например DOCX или EPUB."),
    (r"(.+) is not an ordinary folder \(it may be a link to another place\), so the pictures were not put there\.",
     r"\1 — это не обычная папка (возможно, ссылка на другое место), поэтому рисунки туда не записаны."),
    (r"(.+) declares a document type \(DTD\), which ODT files never have; refused for safety\.",
     r"\1 отклонён из соображений безопасности: в файле объявлен тип документа (DTD), чего в файлах ODT не бывает."),
    (r"The PDF file has too much text to convert\.",
     "В файле PDF слишком много текста, конвертировать нельзя."),
    (r"(.+) has too much text to convert\.",
     r"\1: в файле слишком много текста, конвертировать нельзя."),
    (r"(.+) is too large to convert: the computer ran out of memory\.",
     r"\1: файл слишком большой, компьютеру не хватило памяти для конвертирования."),
    (r"(.+) is too large to convert", r"\1: слишком большой файл, конвертировать нельзя"),
    (r"(.+) could not be converted \((.*)\)\.", r"\1 не удалось конвертировать (\2)."),
    (r"Unsupported output format (.+); use \.epub, \.kepub\.epub, \.azw3, \.docx, \.odt, \.rtf, \.pdf, \.txt, \.html or \.md",
     r"Неподдерживаемый формат результата \1; используйте .epub, .kepub.epub, .azw3, .docx, .odt, .rtf, .pdf, .txt, .html или .md"),
    (r"Some characters cannot be written in (\S+) \((\d+) different ones\) and became \"\?\"\. "
     r"Choose UTF-8 to keep every character\.",
     r"Некоторые символы нельзя записать в кодировке \1 (разных: \2), они заменены на «?». "
     r"Выберите UTF-8, чтобы сохранить все символы."),
    (r"LibreOffice failed: (.*)", r"Ошибка LibreOffice: \1"),
    (r"Making PDF files needs the ReportLab package, which is not installed \(pip install reportlab\)\. "
     r"Or choose LibreOffice: --pdf-maker libreoffice \(in the interface: Settings\)\.",
     "Для создания PDF нужен пакет ReportLab, а он не установлен (pip install reportlab). "
     "Или выберите LibreOffice: --pdf-maker libreoffice (в интерфейсе: «Настройки»)."),
    (r"An? (Word file|web page|Markdown file|text file|RTF file|ODT file|comic book|FB3 book|EPUB book|Kindle book) can be "
     r"converted to (.+); the result's name "
     r"must end in (.+)\.",
     lambda m: f"{KINDS[m.group(1)][0].upper()}{KINDS[m.group(1)][1:]} можно конвертировать в {m.group(2).replace(' or ', ' или ')}; "
               f"имя результата должно оканчиваться на {m.group(3).replace(' or ', ' или ')}."),
    (r"(.+) is not a valid FB3 book: it has no text", r"\1 — некорректная книга FB3: в ней нет текста"),
    (r"(.+) is not a valid FB3 book: (.*)", r"\1 — некорректная книга FB3: \2"),
    (r"This file holds only a sample of the book, not the whole text\.", "В этом файле не вся книга, а только ознакомительный фрагмент."),
    (r"(.+) is not a valid comic book: (.*)", r"\1 — повреждённый файл комикса: \2"),
    (r"(.+) has no pictures to convert\.", r"\1: в комиксе нет рисунков, конвертировать нечего."),
    (r"(.+) is not a text document but an OpenDocument (\S+) file, which cannot be converted\.",
     r"\1 — это не текстовый документ, а файл OpenDocument (\2); его нельзя конвертировать."),
    (r"(.+) unpacks to far more than its size, so it was refused for safety\.",
     r"\1 при распаковке становится во много раз больше, поэтому он отклонён из соображений безопасности."),
    (r"(.+) declares XML entities, which ODT files never use; refused for safety\.",
     r"\1 отклонён из соображений безопасности: в файле объявлены сущности XML, которых в файлах ODT не бывает."),
    (r"(.+) is not a valid (web page|Markdown file|text file|RTF file|ODT file|old Word document): (.*)",
     lambda m: f"{m.group(1)} — повреждённый {KINDS[m.group(2)].replace('веб-страницу', 'файл веб-страницы')}: "
               f"{m.group(3)}"),
    (r"(.+) has no text to convert\.", r"\1: в файле нет текста, конвертировать нечего."),
    (r"(.+) is not an RTF file\.", r"\1 — это не файл RTF."),
    (r"(\d+) picture\(s\) are on the internet, not on this computer, so they were left out\.",
     r"Рисунки, которые находятся в интернете, а не на этом компьютере, пропущены: \1."),
    (r"(\d+) picture\(s\) were not found next to the file, so they were left out: (.*)\.",
     r"Рисунки, которых нет рядом с файлом, пропущены (всего: \1): \2."),
    (r"(\d+) picture\(s\) are only linked to, outside the file, so they were left out: (.*)\.",
     r"Рисунки, на которые файл только ссылается (они хранятся вне файла), пропущены (всего: \1): \2."),
    (r"(\d+) picture\(s\) are in a format that cannot be converted, so they were left out\.",
     r"Рисунки в формате, который нельзя конвертировать, пропущены: \1."),
    (r"(\d+) drawing\(s\) are damaged, empty or have far too many parts, so they were left out\.",
     r"Рисунки, которые повреждены, пусты или состоят из слишком большого числа элементов, пропущены: \1."),
    (r"Reading Markdown files needs the Markdown package, which is not installed \(pip install markdown\)\.",
     "Для чтения файлов Markdown нужен пакет Markdown, а он не установлен (pip install markdown)."),
    (r"(.+) is not a valid Word file: (.*)", r"\1 — повреждённый файл Word: \2"),
    (r"(.+) is not an old Word document \(\.doc\)\.", r"\1 — это не старый документ Word (.doc)."),
    (r"(.+) is not a valid Word document: it is damaged(.*)\.", r"\1 — повреждённый документ Word\2."),
    (r"(.+) was made by Word 6 or Word 95, which cannot be read\. Open it in Word or LibreOffice and save it "
     r"as \.docx first\.",
     r"\1 создан в Word 6 или Word 95, такие файлы не читаются. Откройте его в Word или LibreOffice и "
     r"сохраните как .docx."),
    (r"(.+) is protected with a password, so it cannot be read\.", r"\1 защищён паролем, поэтому его нельзя прочитать."),
    (r"(.+) is a new Word document \(\.docx\) with the wrong name\. Rename it to \.docx and convert it again\.",
     r"\1 — это новый документ Word (.docx) с неверным расширением. Переименуйте его в .docx и конвертируйте снова."),
    (r"(\d+) sign\(s\) from a special symbol font are unknown and are shown as \ufffd\.",
     "Неизвестных знаков из специальных шрифтов: \\1; вместо них показан знак \ufffd."),
    (r"(\d+) drawing\(s\) made in Word cannot be converted, so they were left out\.",
     r"Фигуры и схемы, нарисованные в Word, конвертировать нельзя, поэтому они пропущены: \1."),
    (r'The file "(.+)" inside this document could not be read, so it was left out\.',
     r"Файл «\1», вставленный в этот документ, прочитать не удалось, поэтому он пропущен."),
    (r"A file that belongs to this document is not stored in it, so it was left out\.",
     "В документ должен быть вставлен ещё один файл, но в самом документе его нет, поэтому он пропущен."),
    (r"Old Word \.doc files cannot be read\. Open the file in Word and save it as \.docx first\.",
     "Старые файлы Word .doc не читаются. Откройте файл в Word и сохраните его как .docx."),
    (r"A chart or shape drawn in Word cannot be converted, so it was left out\.",
     "Диаграмму или фигуру, нарисованную в Word, конвертировать нельзя, поэтому она пропущена."),
    (r"LibreOffice could not create the (\S+) file\. ?(.*)", r"LibreOffice не смог создать файл \1. \2"),
    (r"(.+) is not a valid EPUB book: it has no pages", r"\1 — некорректная книга EPUB: в ней нет страниц"),
    (r"(.+) is not a valid EPUB book: 'no package file'",
     r"\1 — некорректная книга EPUB: в ней нет описания книги"),
    (r"(.+) is not a valid EPUB book: (.*)", r"\1 — некорректная книга EPUB: \2"),
    (r"(.+) is copy-protected \(DRM\), so it cannot be read\. "
     r"Only EPUB books without copy protection can be converted\.",
     r"Книга \1 защищена от копирования (DRM), поэтому её нельзя прочитать. "
     r"Конвертировать можно только книги EPUB без защиты от копирования."),
    (r"(.+) is not a Kindle book \(\.mobi, \.prc, \.azw or \.azw3\)\.",
     r"\1 — это не книга Kindle (.mobi, .prc, .azw или .azw3)."),
    (r"(.+) is a newer Kindle book \(KFX\), which cannot be read\.",
     r"\1 — новая книга Kindle в формате KFX, её прочитать нельзя."),
    (r"(.+) is an old Topaz Kindle book, which cannot be read\.",
     r"\1 — старая книга Kindle в формате Topaz, её прочитать нельзя."),
    (r"(.+) is not a valid Kindle book: it is damaged \((.*)\)\.",
     r"\1 — некорректная книга Kindle: она повреждена (\2)."),
    (r"The Kindle book (.+) is damaged\.", r"Книга Kindle \1 повреждена."),
    (r"(.+) is not a valid Kindle book: parts of it are missing\.",
     r"\1 — некорректная книга Kindle: в ней не хватает частей."),
    (r"(.+) is not a valid Kindle book: its text is packed in an unknown way\.",
     r"\1 — некорректная книга Kindle: её текст сжат неизвестным способом."),
    (r"(.+) is not a valid Kindle book: its packed text cannot be read\.",
     r"\1 — некорректная книга Kindle: её сжатый текст не читается."),
    (r"(.+) is not a valid Kindle book: it has no pages", r"\1 — некорректная книга Kindle: в ней нет страниц"),
    (r"(.+) is not a valid Kindle book: (.*)", r"\1 — некорректная книга Kindle: \2"),
    (r"(.+) is copy-protected \(DRM\), so it cannot be read\. "
     r"Only Kindle books without copy protection can be converted\.",
     r"Книга \1 защищена от копирования (DRM), поэтому её нельзя прочитать. "
     r"Конвертировать можно только книги Kindle без защиты от копирования."),
    (r'Page "(.*)" has errors; it was read as far as possible\.',
     r"На странице «\1» есть ошибки; она прочитана, насколько это возможно."),
    (r"Parts of the book that do not exist in the FB2 format \((.*)\) were read as ordinary text\.",
     r"Элементы книги, которых нет в формате FB2 (\1), прочитаны как обычный текст."),
    (r"Text that was outside the paragraphs was put into separate paragraphs\.",
     "Текст, стоявший в книге вне абзацев, помещён в отдельные абзацы."),
    (r"Paragraphs nested in others were made separate\.",
     "Абзацы, вложенные в другие абзацы, стали отдельными абзацами."),
    (r"(\d+) page\(s\) are not stored in the book, so their text is missing: (.*)\.",
     r"Некоторые страницы в файле книги отсутствуют (всего: \1), поэтому их текст пропал: \2."),
    (r"(\d+) part\(s\) of the book's text are damaged, so some text is missing\.",
     r"Повреждённых частей текста книги: \1; часть текста пропала."),
    (r'Page "(.*)" unpacks to far more than its size, so it was left out for safety\.',
     r"Страница «\1» при распаковке становится во много раз больше, поэтому пропущена из соображений безопасности."),
    (r'Page "(.*)" could not be read \((.*)\), so it was left out\.',
     r"Страницу «\1» не удалось прочитать (\2), поэтому она пропущена."),
    (r'The font "(.*)" was not found on this computer, so (.+) was used\.',
     r"Шрифт «\1» не найден на этом компьютере, поэтому использован \2."),
    (r"(\d+) different characters are not in the font (.+?), so they show as empty boxes \(for example: (.*)\)\.",
     r"В шрифте \2 отсутствуют некоторые символы (\1), поэтому вместо них отображаются пустые квадратики. Например: \3."),
    (r"No font for the PDF was found on this computer\. Install a TrueType font such as DejaVu Sans or "
     r"Liberation Sans, or choose LibreOffice in Settings\.",
     "На этом компьютере не найден шрифт для PDF. Установите шрифт TrueType, например DejaVu Sans или Liberation "
     "Sans, или выберите LibreOffice в настройках."),
    (r"A part of the book \(such as a very large table\) does not fit on a page, so the PDF could not be made\. "
     r"Choose LibreOffice in Settings to make the PDF of this book\.",
     "Часть книги (например, очень большая таблица) не помещается на страницу, поэтому PDF не создан. Выберите "
     "LibreOffice в настройках, чтобы создать PDF этой книги."),
]

KINDS = {"Word file": "файл Word", "web page": "веб-страницу", "Markdown file": "файл Markdown",
         "text file": "текстовый файл", "RTF file": "файл RTF", "ODT file": "файл ODT", "old Word document": "старый документ Word", "comic book": "комикс",
         "FB3 book": "книгу FB3", "EPUB book": "книгу EPUB", "Kindle book": "книгу Kindle"}

language = "en"


# Month names as they follow a day number ("19 декабря 2026"), for the release date in the About window.
MONTHS_RU = ("января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября",
             "ноября", "декабря")


def ru_number(number):
    """1,000,000 written the Russian way: 1 000 000 (with narrow spaces that do not break)."""
    return number.replace(",", "\u202f")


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
    m = re.fullmatch(r'Page "([^"]*)": (.*)', text, re.S)
    if m:
        return f"Страница «{m.group(1)}»: {message(m.group(2))}"
    for pattern, ru in ERRORS:
        if re.fullmatch(pattern, text, re.S):
            return re.sub(pattern, ru, text, count=1, flags=re.S)
    return text


APP_FOLDER = "Konvertum"
OLD_APP_FOLDER = "FB2Converter"  # the program's name up to 0.16.1


def settings_file():
    """Where settings are saved: the Konvertum folder."""
    base = os.environ.get("APPDATA") or Path.home() / ".config"
    return Path(base) / APP_FOLDER / "settings.json"


def _settings_to_read():
    """The settings file to read: Konvertum's, or, until it exists, the one saved by FB2 Converter (0.16.1 and
    older), so that earlier choices carry over. The old file is only read, never changed or removed; the next
    save writes everything to the new folder."""
    path = settings_file()
    old = path.parent.parent / OLD_APP_FOLDER / "settings.json"
    return old if not path.exists() and old.is_file() else path


def load_language():
    """The interface language saved last time; English if none was saved."""
    global language
    try:
        saved = json.loads(_settings_to_read().read_text(encoding="utf-8")).get("language")
    except (OSError, ValueError, AttributeError, RecursionError):
        saved = None
    language = saved if isinstance(saved, str) and saved in LANGUAGES else "en"
    return language


def load_settings():
    """Everything saved in the settings file; empty if there is none."""
    try:
        data = json.loads(_settings_to_read().read_text(encoding="utf-8"))
        whole = json.dumps(data, ensure_ascii=False).encode("utf-8", "replace")  # without halves of letters
        data = json.loads(whole.decode("utf-8"))
    except (OSError, ValueError, RecursionError):
        return {}
    return data if isinstance(data, dict) else {}


def save_settings(**values):
    """Add values to the settings file; returns False if it could not be saved."""
    path = settings_file()
    try:
        data = load_settings()
        data.update(values)
        path.parent.mkdir(parents=True, exist_ok=True)
        write_whole(path, json.dumps(data, ensure_ascii=False, indent=1))
        return True
    except (OSError, ValueError):
        return False


def write_whole(path, text):
    """Write text to path all at once: it goes to a new file next to it first, which then takes the old
    file's place in one step, so a crash or power cut leaves either the old file or the new one, whole."""
    fd, part = tempfile.mkstemp(prefix=path.name + ".", suffix=".part", dir=str(path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(text)
            f.flush()
            os.fsync(f.fileno())
        os.replace(part, str(path))
    except BaseException:
        try:
            os.remove(part)
        except OSError:
            pass
        raise


def save_language(code):
    """Remember the interface language for the next start; returns False if it could not be saved."""
    global language
    language = code
    return save_settings(language=code)
