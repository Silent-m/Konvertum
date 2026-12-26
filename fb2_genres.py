"""Genres of FB2 books, which are written as codes such as "sf_fantasy", and the words that other books use.

An FB2 book names its genres with codes from a fixed list; e-book libraries sort books by them. Other
formats name the subject in words ("Fantasy fiction", "Детектив"). Here a code becomes a word in the
book's language for an EPUB book, and the words of an EPUB or Kindle book become codes for an FB2 book.
"""
import re

# code: (English, Russian). Codes not listed here are kept as they are.
GENRES = {
    "prose": ("Fiction", "Проза"),
    "prose_classic": ("Classic fiction", "Классическая проза"),
    "prose_history": ("Historical fiction", "Историческая проза"),
    "prose_contemporary": ("Contemporary fiction", "Современная проза"),
    "prose_counter": ("Counterculture", "Контркультура"),
    "prose_rus_classic": ("Russian classics", "Русская классическая проза"),
    "prose_su_classics": ("Soviet classics", "Советская классическая проза"),
    "prose_military": ("War fiction", "Проза о войне"),
    "short_story": ("Short stories", "Рассказ"),
    "sf": ("Science fiction", "Научная фантастика"),
    "sf_history": ("Alternate history", "Альтернативная история"),
    "sf_action": ("Action science fiction", "Боевая фантастика"),
    "sf_epic": ("Epic science fiction", "Эпическая фантастика"),
    "sf_heroic": ("Heroic fantasy", "Героическая фантастика"),
    "sf_detective": ("Science fiction mystery", "Детективная фантастика"),
    "sf_cyberpunk": ("Cyberpunk", "Киберпанк"),
    "sf_space": ("Space fiction", "Космическая фантастика"),
    "sf_social": ("Social science fiction", "Социально-психологическая фантастика"),
    "sf_horror": ("Horror", "Ужасы и мистика"),
    "sf_humor": ("Humorous science fiction", "Юмористическая фантастика"),
    "sf_fantasy": ("Fantasy", "Фэнтези"),
    "city_fantasy": ("Urban fantasy", "Городское фэнтези"),
    "det_classic": ("Classic mystery", "Классический детектив"),
    "det_police": ("Police procedural", "Полицейский детектив"),
    "det_action": ("Action thriller", "Боевик"),
    "det_irony": ("Comic mystery", "Иронический детектив"),
    "det_history": ("Historical mystery", "Исторический детектив"),
    "det_espionage": ("Spy fiction", "Шпионский детектив"),
    "det_crime": ("Crime fiction", "Криминальный детектив"),
    "det_political": ("Political thriller", "Политический детектив"),
    "det_maniac": ("Psychological thriller", "Маньяки"),
    "det_hard": ("Hardboiled", "Крутой детектив"),
    "thriller": ("Thriller", "Триллер"),
    "detective": ("Mystery", "Детектив"),
    "love_contemporary": ("Contemporary romance", "Современные любовные романы"),
    "love_history": ("Historical romance", "Исторические любовные романы"),
    "love_detective": ("Romantic suspense", "Остросюжетные любовные романы"),
    "love_short": ("Short romance", "Короткие любовные романы"),
    "love_erotica": ("Erotica", "Эротика"),
    "love": ("Romance", "Любовные романы"),
    "adv_western": ("Western", "Вестерн"),
    "adv_history": ("Historical adventure", "Исторические приключения"),
    "adv_indian": ("Native American adventure", "Приключения про индейцев"),
    "adv_maritime": ("Sea stories", "Морские приключения"),
    "adv_geo": ("Travel and geography", "Путешествия и география"),
    "adv_animal": ("Animal stories", "Природа и животные"),
    "adventure": ("Adventure", "Приключения"),
    "child_tale": ("Fairy tales", "Сказка"),
    "child_verse": ("Poetry for children", "Детские стихи"),
    "child_prose": ("Children's fiction", "Детская проза"),
    "child_sf": ("Children's science fiction", "Детская фантастика"),
    "child_det": ("Children's mystery", "Детские остросюжетные"),
    "child_adv": ("Children's adventure", "Детские приключения"),
    "child_education": ("Children's education", "Детская образовательная литература"),
    "children": ("Children's books", "Детская литература"),
    "poetry": ("Poetry", "Поэзия"),
    "dramaturgy": ("Drama", "Драматургия"),
    "antique_ant": ("Classical antiquity", "Античная литература"),
    "antique_european": ("European classics", "Европейская старинная литература"),
    "antique_russian": ("Old Russian literature", "Древнерусская литература"),
    "antique_east": ("Old Eastern literature", "Древневосточная литература"),
    "antique_myths": ("Myths and legends", "Мифы. Легенды. Эпос"),
    "antique": ("Old literature", "Старинная литература"),
    "sci_history": ("History", "История"),
    "sci_psychology": ("Psychology", "Психология"),
    "psy_generic": ("Psychology", "Общая психология"),
    "sci_culture": ("Culture", "Культурология"),
    "sci_religion": ("Religious studies", "Религиоведение"),
    "sci_philosophy": ("Philosophy", "Философия"),
    "sci_politics": ("Politics", "Политика"),
    "sci_business": ("Business", "Деловая литература"),
    "sci_juris": ("Law", "Юриспруденция"),
    "sci_linguistic": ("Linguistics", "Языкознание"),
    "sci_medicine": ("Medicine", "Медицина"),
    "sci_phys": ("Physics", "Физика"),
    "sci_math": ("Mathematics", "Математика"),
    "sci_chem": ("Chemistry", "Химия"),
    "sci_biology": ("Biology", "Биология"),
    "sci_tech": ("Technology", "Технические науки"),
    "science": ("Science", "Научная литература"),
    "comp_programming": ("Programming", "Программирование"),
    "computers": ("Computers", "Компьютерная литература"),
    "ref_encyc": ("Encyclopedias", "Энциклопедии"),
    "ref_dict": ("Dictionaries", "Словари"),
    "ref_ref": ("Reference", "Справочники"),
    "ref_guide": ("Guides", "Руководства"),
    "reference": ("Reference books", "Справочная литература"),
    "nonf_biography": ("Biography", "Биографии и мемуары"),
    "nonf_publicism": ("Journalism", "Публицистика"),
    "nonf_criticism": ("Criticism", "Критика"),
    "design": ("Art and design", "Искусство и дизайн"),
    "nonfiction": ("Nonfiction", "Документальная литература"),
    "religion_rel": ("Religion", "Религия"),
    "religion_esoterics": ("Esoterics", "Эзотерика"),
    "religion_self": ("Self-improvement", "Самосовершенствование"),
    "religion": ("Religion and spirituality", "Религиозная литература"),
    "humor_anecdote": ("Jokes", "Анекдоты"),
    "humor_prose": ("Humorous fiction", "Юмористическая проза"),
    "humor_verse": ("Humorous poetry", "Юмористические стихи"),
    "humor": ("Humor", "Юмор"),
    "home_cooking": ("Cooking", "Кулинария"),
    "home_pets": ("Pets", "Домашние животные"),
    "home_crafts": ("Hobbies and crafts", "Хобби и ремёсла"),
    "home_entertain": ("Entertainment", "Развлечения"),
    "home_health": ("Health", "Здоровье"),
    "home_garden": ("Gardening", "Сад и огород"),
    "home_diy": ("Do it yourself", "Сделай сам"),
    "home_sport": ("Sports", "Спорт"),
    "home_sex": ("Sex and family", "Семейные отношения"),
    "home": ("Home and family", "Домоводство"),
    "essays": ("Essays", "Эссе"),
    "aphorism_quote": ("Quotations", "Афоризмы и цитаты"),
}

# Words of other books' subjects, looked for in this order, so that the more exact word wins
# ("science fiction" before "fiction"). Each is a regular expression matched in lower case.
SUBJECT_WORDS = [
    (r"science fiction|научная фантастика|science-fiction|sci-fi|\bsf\b|фантастика|utopia|dystopia", "sf"),
    (r"alternat\w* history|альтернативная история", "sf_history"),
    (r"cyberpunk|киберпанк", "sf_cyberpunk"),
    (r"horror|ghost stor|vampire|ужас|мистика|épouvante", "sf_horror"),
    (r"fairy tale|сказк|conte de fées|contes|märchen|folklore", "child_tale"),
    (r"fantasy|фэнтези|fantastique", "sf_fantasy"),
    (r"detective|mystery|mysteries|crime|detektiv|детектив|policier|криминал|roman noir", "detective"),
    (r"thriller|suspense|триллер", "thriller"),
    (r"spy|espionage|шпион", "det_espionage"),
    (r"romance|любовн|roman d'amour|liebesroman", "love_contemporary"),
    (r"historical fiction|исторический роман|историческая проза|roman historique|historischer roman", "prose_history"),
    (r"psychological fiction|didactic fiction|domestic fiction|психологическ", "prose_classic"),
    (r"western|вестерн", "adv_western"),
    (r"sea stor|maritime|морск|pirate", "adv_maritime"),
    (r"adventure|приключен|aventure|abenteuer", "adventure"),
    (r"juvenile|children|детск|jeunesse|kinder", "children"),
    (r"poetry|poems|verse|поэзия|стихи|poésie|gedichte|lyrik", "poetry"),
    (r"drama|plays|tragedies|comedies|theater|theatre|пьес|драм|théâtre", "dramaturgy"),
    (r"humou?r|satire|юмор|сатир|humoristique", "humor"),
    (r"biograph|memoir|autobiograph|мемуар|биограф|mémoires", "nonf_biography"),
    (r"essays|эссе|essais", "essays"),
    (r"philosoph|философ", "sci_philosophy"),
    (r"religio|bible|christian|theolog|религи|библи", "religion"),
    (r"psycholog|психолог", "psy_generic"),
    (r"politic|политик", "sci_politics"),
    (r"histor|истори|geschichte", "sci_history"),
    (r"cooking|cookery|recipes|кулинар|cuisine", "home_cooking"),
    (r"short stor|рассказ|nouvelles|erzählungen", "short_story"),
    (r"war stor|военн|guerre", "prose_military"),
    (r"fiction|роман|проза|novel|romans|prosa", "prose_classic"),
]
NAMES = {name.lower(): code for code, names in GENRES.items() for name in names}
# Codes that some libraries use but the FB2 list does not have, and the listed code written instead.
WRITTEN = {"prose": "prose_classic", "prose_contemporary": "prose_classic", "love": "love_contemporary",
           "sci_psychology": "psy_generic", "sci_business": "nonfiction", "sf_epic": "sf", "det_maniac": "thriller",
           "adv_indian": "adventure"}


def genre_name(code, lang):
    """The readable name of an FB2 genre code in the book's language (Russian or else English), or the code."""
    names = GENRES.get(code.strip())
    if not names:
        return code
    return names[1] if lang.split("-")[0] in ("ru", "uk", "be") else names[0]


def genre_codes(subjects):
    """FB2 genre codes for the subjects of a book (words such as "Fantasy fiction", "Детектив", or FB2 codes
    themselves), in the order found, without repeats; [] when none is recognised."""
    codes = []
    for subject in subjects:
        text = subject.strip().lower()
        if not text:
            continue
        found = NAMES.get(text) or (text if text in GENRES else None)
        found = WRITTEN.get(found, found)
        if found is None:
            parts = [p.strip() for p in text.split("--")]
            for part in parts[-1:] + parts[:-1]:  # "Russia -- History -- Fiction" is a novel: the last part decides
                found = next((code for pattern, code in SUBJECT_WORDS if re.search(pattern, part)), None)
                if found:
                    break
        if found and found not in codes:
            codes.append(found)
    if "prose_classic" in codes and len(codes) > 1:  # "Fiction" adds nothing to a more exact genre
        codes.remove("prose_classic")
    return codes[:5]
