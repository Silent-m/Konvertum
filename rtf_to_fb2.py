"""RTF (.rtf) to FictionBook 2 (.fb2).

Reads Rich Text Format as Word, LibreOffice, WordPad and this program write it: headings (by their
outline level or their style, such as "Heading 1" or "Заголовок 1") become chapters, footnotes and
endnotes become FB2 notes, and bold, italic, underlined, struck-out, raised and lowered text,
links, tables and PNG and JPEG pictures are kept. The title and authors come from the document's
properties. A table of contents made by the word processor is left out, because the converted
book makes its own. Text in any of the usual code pages (Russian, Western, Greek and others) and in
Unicode is read.
"""
import binascii
import codecs
import re
from bisect import bisect_right
from pathlib import Path

from lxml import etree
from lxml import html as lxml_html

import book_extras as extras
import fb2_cancel
import fb2_changes
import fb2_encoding
import symbol_fonts
from epub_to_fb2 import ITEM, MARK
from zip_limits import MAX_ELEMENTS, ElementBudget, TooManyElements, too_many
from html_to_fb2 import (
    EPUB_NS, DocumentError, Pictures, looks_like_names, page_book, read_document, split_names, tidy)

CHARSETS = {0: "cp1252", 77: "mac_roman", 128: "cp932", 129: "cp949", 130: "johab", 134: "gb2312", 136: "big5",
            161: "cp1253", 162: "cp1254", 163: "cp1258", 177: "cp1255", 178: "cp1256", 186: "cp1257",
            204: "cp1251", 222: "cp874", 238: "cp1250", 255: "cp437"}
SYMBOLS = {"emdash": "—", "endash": "–", "lquote": "‘", "rquote": "’", "ldblquote": "“", "rdblquote": "”",
           "bullet": "•", "emspace": " ", "enspace": " ", "qmspace": " ", "tab": " ", "zwj": "", "zwnj": "",
           "ltrmark": "", "rtlmark": "", "zwbo": "", "zwnbo": ""}
SKIPPED = {"colortbl", "header", "footer", "headerl", "headerr", "headerf", "footerl", "footerr", "footerf",
           "ftnsep", "ftnsepc", "ftncn", "aftnsep", "aftnsepc", "aftncn", "xe", "tc", "rxe", "txe", "nonshppict",
           "pn", "pntxta", "pntxtb", "shprslt", "objdata", "objclass", "themedata", "colorschememapping",
           "latentstyles", "datastore", "listtable", "listoverridetable", "rsidtbl", "generator", "mmathPr",
           "xmlnstbl", "pgdsctbl", "revtbl", "filetbl", "userprops", "docvar", "annotation", "atnid",
           "atnauthor", "atrfstart", "atrfend", "bkmkend", "fldtype", "operator", "company", "category",
           "manager", "hlinkbase", "comment", "printim", "buptim", "revtim", "creatim", "version", "vern",
           "edmin", "nofpages", "nofwords", "nofchars", "nofcharsws", "id", "passwordhash", "pgptbl",
           "protusertbl", "wgrffmtfilter", "fchars", "lchars", "template", "nesttableprops", "listpicture",
           "panose", "falt", "fname", "fontemb", "fontfile", "background", "mhtmltag", "htmltag",
           "oldcprops", "oldpprops", "oldsprops", "oldtprops", "ud"}
INFO_FIELDS = {"title", "author", "subject", "keywords", "doccomm"}
LANGUAGES = {1049: "ru", 1058: "uk", 1059: "be", 1033: "en", 2057: "en", 1031: "de", 1036: "fr", 3082: "es",
             1034: "es", 1040: "it", 1045: "pl", 1026: "bg", 1029: "cs", 1087: "kk", 2070: "pt", 1046: "pt",
             1043: "nl", 1035: "fi", 1053: "sv", 1062: "lv", 1063: "lt", 1061: "et", 1037: "he", 1041: "ja",
             2052: "zh", 1032: "el", 1055: "tr", 1038: "hu", 1048: "ro", 1050: "hr", 1051: "sk", 1060: "sl"}
TOKEN = re.compile(r"\\([a-zA-Z]{1,32})(-?\d{1,10})? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z'])|([{}])|[\r\n]+|"
                   r"([^\\{}\r\n]+)", re.S)
HEADING_STYLE = re.compile(r"^(?:heading|заголовок|überschrift|titre|título|titolo|nagłówek)\s*(\d)$", re.I)
TITLE_STYLE = re.compile(r"^(?:title|название|заголовок|titel|titre|título|titolo|tytuł)$", re.I)
TOC_STYLE = re.compile(r"^(?:toc\s*\d*|toc heading|оглавление\s*\d*|заголовок оглавления|"
                       r"inhaltsverzeichnis\s*\d*|table des matières\s*\d*|contents\s*\d*)$", re.I)
QUOTE_STYLE = re.compile(r"quote|epigraph|цитата|эпиграф|zitat|citation", re.I)
SUBTITLE_STYLE = re.compile(r"^(?:subtitle|подзаголовок|untertitel|sous-titre)$", re.I)
MAX_CELLS = 1000  # cells of a table row that are described; Word allows 63
MAX_ENTRIES = 100_000  # fonts, colours or styles in one file
MAX_PIECES = 5_000_000  # pieces of text in one paragraph, some of them single letters
MAX_GROUP_DEPTH = 300
HEADS = {"header": ("header", "default"), "headerr": ("header", "default"), "headerl": ("header", "even"),
         "headerf": ("header", "first"), "footer": ("footer", "default"), "footerr": ("footer", "default"),
         "footerl": ("footer", "even"), "footerf": ("footer", "first")}
LOOK = ("face", "size", "fore", "marker", "back", "small")  # the parts of a text's look beyond FB2 (see book_extras)
NO_LOOK = dict.fromkeys(LOOK)


class Field:
    def __init__(self):
        self.inst = []
        self.link = None
        self.toc = False
        self.page = None  # "page" or "pages": a field that shows the number of the page, or of all pages


def joined_text(segments):
    """segments with each run of text pieces of the same look and link joined into one: RTF gives many
    letters one by one (each Cyrillic letter has its own code), and adding them to the paragraph one at a
    time took a time that grew with the square of its length."""
    out, run = [], []
    for seg in segments:
        if seg[0] == "text" and run and run[0][2:] == seg[2:]:
            run.append(seg)
            continue
        if run:
            out.append(("text", "".join(piece[1] for piece in run)) + run[0][2:])
            run = []
        if seg[0] == "text":
            run = [seg]
        else:
            out.append(seg)
    if run:
        out.append(("text", "".join(piece[1] for piece in run)) + run[0][2:])
    return out


def codepage(number):
    """The Python codec for a Windows code page number; the Western one for a number that does not exist."""
    try:
        return codecs.lookup(f"cp{number}").name
    except LookupError:
        return "cp1252"


class Reader:
    def __init__(self, data, pictures, budget=None):
        self.data = data  # the file as a str with one character per byte
        self.pictures = pictures
        self.budget = budget  # an ElementBudget, charged for each paragraph as it is made
        self.high = None  # the first half of a character outside the basic range, waiting for its second half
        self.codepage = "cp1252"
        self.lost = 0  # characters that could not be read in their code page
        self.fonts = {}  # font number -> Python codec
        self.default_font = None
        self.styles = {}  # paragraph style number -> (name, outline level)
        self.info = {k: [] for k in INFO_FIELDS}
        self.notes = []  # (number, [paragraph elements])
        self.blocks = []  # (kind, element): kind is "p", "h", "title", "quote", "table"
        self.state = self.new_state()
        self.stack = []
        self.para = self.new_para()
        self.segments = []  # the paragraph being read
        self.target = self.blocks  # where finished paragraphs go: the text or a note
        self.table = None  # rows of cells of paragraphs
        self.row = None
        self.cell = None
        self.cells_def = []  # merge flags of the cells of the current row: (horizontal, vertical)
        self.boxes = []  # paragraphs of text boxes, which follow the paragraph that they are anchored to
        self.around = []  # what was being read when a text box began
        self.bytes = bytearray()  # \'hh bytes waiting to be decoded together
        self.skip_chars = 0
        self.other_pictures = 0
        self.style_now = None
        self.font_now = None
        self.pending_flags = None
        self.lang_counts = {}
        # What goes beyond FB2, read only if the result can hold it.
        self.wanted, self.looks = extras.wanted(), extras.look_wanted()
        self.font_names = {}  # font number -> name
        self.colors, self.color_now = [], None
        self.look_counts = {}  # (font number, size) -> letters, to find the look of ordinary text
        self.inner = []  # the tables inside the cell being read, the innermost last: [rows, row, cell]
        self.comment_numbers = {}  # the file's number of a comment -> its number in the book
        self.comment_author = []
        self.filled = set()  # the comments whose text was found
        self.heads = {}  # (kind, page) -> [[alignment, pieces]]
        self.first_page, self.even_pages = False, False

    @staticmethod
    def new_state():
        return {"dest": "text", "skip": False, "b": False, "i": False, "u": False, "s": False, "sup": False,
                "sub": False, "font": None, "uc": 1, "field": None, "discard": False, "link": None,
                "star": False, "pict": None,
                "deleted": False, "moved": False, "label": False, "list": False, "shape": None, "box": False, **NO_LOOK}

    @staticmethod
    def new_para():
        return {"style": 0, "align": "", "intbl": False, "outline": None, "li": 0, "fi": 0, "itap": 1, "ls": 0, "ilvl": 0}

    # ---------- reading ----------
    def run(self):
        data = self.data
        pos, end = 0, len(data)
        while pos < end:
            fb2_cancel.check()
            m = TOKEN.match(data, pos)
            if m is None:
                pos += 1
                continue
            pos = m.end()
            word, arg, hexa, symbol, brace, text = m.groups()
            if word is not None:
                if word == "bin" and arg:
                    count = max(0, int(arg))
                    if self.state["pict"] is not None and not self.state["skip"]:
                        self.state["pict"]["bin"] = data[pos:pos + count].encode("latin-1")
                    pos += count
                    continue
                self.flush_bytes()
                self.control(word, int(arg) if arg is not None else None)
            elif hexa is not None:
                if self.skip_chars:
                    self.skip_chars -= 1
                    continue
                if not self.state["skip"]:
                    self.bytes.append(int(hexa, 16))
            elif symbol is not None:
                self.flush_bytes()
                self.symbol(symbol)
            elif brace == "{":
                self.flush_bytes()
                self.skip_chars = 0
                if len(self.stack) > MAX_GROUP_DEPTH:
                    raise DocumentError("nested too deeply")
                self.stack.append(self.state)
                self.state = dict(self.state, star=False)
            elif brace == "}":
                self.flush_bytes()
                self.skip_chars = 0
                self.close_group()
            elif text is not None:
                self.flush_bytes()
                if self.skip_chars:
                    cut = min(self.skip_chars, len(text))
                    self.skip_chars -= cut
                    text = text[cut:]
                if text:
                    self.raw_text(text)
        self.flush_bytes()
        self.end_paragraph()
        self.end_table()

    def raw_text(self, text):
        if self.state["skip"]:
            return
        font = self.signs_font()
        if font:
            text = symbol_fonts.text(font, text)
        elif not text.isascii():  # bytes written as they are, not as \'hh
            text = self.decode(text.encode("latin-1"))
        self.add_text(text)

    def signs_font(self):
        """The name of the font of the text, if it is one with signs in the places of letters; or ""."""
        state = self.state
        if state["dest"] not in ("text", "footnote") or state["list"]:
            return ""
        name = self.font_names.get(state["font"] if state["font"] is not None else self.default_font, "").strip().rstrip(";")
        return name if symbol_fonts.is_one(name) else ""

    def decode(self, raw):
        font = self.signs_font()
        if font:
            return symbol_fonts.text(font, raw.decode("latin-1"))
        text, lost = fb2_encoding.decode(raw, self.font_codec())
        self.lost += lost
        return text

    def font_codec(self):
        return self.fonts.get(self.state["font"], self.codepage) if self.state["font"] is not None else \
            self.fonts.get(self.default_font, self.codepage)

    def flush_bytes(self):
        if self.bytes:
            raw, self.bytes = bytes(self.bytes), bytearray()
            self.add_text(self.decode(raw))

    def close_group(self):
        closing = self.state
        if not self.stack:
            return
        self.state = self.stack.pop()
        dest = closing["dest"]
        if closing["skip"] and not self.state["skip"]:
            return
        if closing["box"] and self.state["dest"] == "shape":
            self.end_box()
        elif dest == "footnote" and self.state["dest"] != "footnote":
            self.end_paragraph()
            self.target = self.saved_target
            self.segments, self.para = self.saved_segments, self.saved_para
        elif dest == "annotation" and self.state["dest"] != "annotation":
            self.end_comment(closing["comment"])
        elif dest == "atrf" and self.state["dest"] != "atrf":
            self.segments.append(("mark", closing["at"], self.comment_number("".join(closing["ref"]).strip())))
        elif closing.get("outer_cells") is not None and self.state.get("outer_cells") is None:
            self.cells_def, self.pending_flags = closing["outer_cells"], None
        elif dest == "pict" and self.state["dest"] != "pict":
            self.picture(closing["pict"])
        elif dest == "fldinst" and self.state["dest"] != "fldinst":
            self.field_instruction(closing["field"])
        elif dest == "stylesheet-entry" and self.state["dest"] == "stylesheet":
            style = self.style_now
            if style and style["kind"] == "s":
                name = "".join(style["name"]).strip().rstrip(";").strip()
                if len(self.styles) < MAX_ENTRIES:
                    self.styles[style["num"]] = (name, style["outline"])
        elif dest == "bookmark" and self.state["dest"] != "bookmark":
            name = "".join(closing["bookmark"]).strip()
            if name and not self.state["discard"]:
                self.segments.append(("anchor", name))

    # ---------- control words ----------
    def control(self, word, arg):
        state = self.state
        if word in ("u",) and arg is not None:
            self.flush_bytes()
            if not state["skip"]:
                code = arg + 65536 if arg < 0 else arg
                high, self.high = self.high, None
                if 0xD800 <= code < 0xDC00:  # the first half of a character outside the basic range, such as 😀
                    self.high = code
                elif state["dest"] in ("text", "footnote", "info", "stylesheet-entry", "fldinst", "head", "annotation",
                                       "atnauthor", "picprop", "fonttbl-entry"):
                    if 0xDC00 <= code < 0xE000 and high is not None:  # its second half
                        code = 0x10000 + ((high - 0xD800) << 10) + (code - 0xDC00)
                    elif high is not None:
                        self.add_text("\ufffd")
                    sign = symbol_fonts.sign(self.signs_font(), code)
                    self.add_text(sign if sign else chr(code) if code < 0x110000 and not 0xD800 <= code < 0xE000 else "\ufffd")
            self.skip_chars = state["uc"]
            return
        if self.skip_chars:  # a control word standing in for a Unicode letter already read
            self.skip_chars -= 1
            return
        if state["skip"]:
            return
        dest = state["dest"]
        star = state["star"]
        state["star"] = False
        if self.wanted and self.beyond(word, arg, dest):
            return
        if word in ("shp", "do", "shpinst") or dest == "shape":
            self.shape(word)
            return
        if word in ("listtext", "pntext"):
            state["list"] = True
        if word == "annotation":
            self.pictures.comments += 1
        elif word.lower() == "momath":  # a formula made in Word
            self.pictures.lost_formulas += 1
        if word in SKIPPED or star and word not in ("shppict", "bkmkstart", "fldinst", "footnote"):
            state["skip"] = True
            return
        if dest == "fonttbl" or dest == "fonttbl-entry":
            if word == "f" and arg is not None:
                self.font_now = arg if len(self.fonts) + len(self.font_names) < 2 * MAX_ENTRIES else 0
                state["dest"] = "fonttbl-entry"
            elif word == "fcharset" and arg is not None and self.font_now is not None:
                codec = CHARSETS.get(arg)
                if codec:
                    self.fonts[self.font_now] = codec
            elif word == "cpg" and arg and self.font_now is not None:
                self.fonts[self.font_now] = codepage(arg)
            return
        if dest == "stylesheet":
            self.style_now = {"num": 0, "kind": "s", "name": [], "outline": None}
            state["dest"] = dest = "stylesheet-entry"
        if dest == "stylesheet-entry":
            if word == "s" and arg is not None:
                self.style_now.update(num=arg, kind="s")
            elif word in ("cs", "ds", "ts"):
                self.style_now["kind"] = word
            elif word == "outlinelevel" and arg is not None:
                self.style_now["outline"] = arg
            return
        handler = DESTINATIONS.get(word)
        if handler:
            handler(self, arg)
            return
        if word == "bkmkstart":
            state["dest"] = "bookmark"
            state["bookmark"] = []
            return
        if dest in ("info", "fldinst", "bookmark"):
            return
        if dest == "pict":
            pict = state["pict"]
            if word in ("pngblip", "jpegblip", "emfblip", "wmetafile", "macpict", "dibitmap", "wbitmap",
                        "pmmetafile"):
                pict["kind"] = word
            return
        self.format(word, arg)

    def format(self, word, arg):
        state, para = self.state, self.para
        on = arg is None or arg != 0
        if self.left_out() and word in ("par", "line") or self.left_out() and word in SYMBOLS:
            return  # a deleted end of a paragraph joins it with the next one
        if word == "par":
            self.end_paragraph()
        elif word == "pard":
            self.para = self.new_para()
        elif word == "plain":
            state.update(b=False, i=False, u=False, s=False, sup=False, sub=False, deleted=False, moved=False, **NO_LOOK)
        elif word == "b":
            state["b"] = on
        elif word == "i":
            state["i"] = on
        elif word in ("ul", "uld", "uldb", "ulw", "ulth", "uldash", "ulwave"):
            state["u"] = on
        elif word == "ulnone":
            state["u"] = False
        elif word in ("strike", "striked"):
            state["s"] = on
        elif word == "deleted":  # with Track Changes
            state["deleted"] = on
        elif word == "mvf":  # moved away from here
            state["moved"] = on
        elif word == "super":
            state.update(sup=on, sub=False)
        elif word == "sub":
            state.update(sub=on, sup=False)
        elif word == "nosupersub":
            state.update(sup=False, sub=False)
        elif word == "f" and arg is not None:
            state["font"] = state["face"] = arg
        elif word == "uc" and arg is not None:
            state["uc"] = max(0, arg)
        elif word == "s" and arg is not None:
            para["style"] = arg
        elif word == "outlinelevel" and arg is not None:
            para["outline"] = arg
        elif word in ("qc", "qr", "qj", "ql"):
            para["align"] = {"qc": "center", "qr": "right", "qj": "", "ql": ""}[word]
        elif word == "li" and arg is not None:
            para["li"] = arg
        elif word == "fi" and arg is not None:
            para["fi"] = arg
        elif word == "intbl":
            para["intbl"] = True
        elif word == "itap" and arg is not None:
            para["intbl"] = arg > 0
            para["itap"] = max(1, min(arg, extras.MAX_NESTED))
        elif word == "cell":
            self.end_cell()
        elif word == "nestcell" and self.nests():
            self.end_paragraph()
            self.at_depth(self.para["itap"])
            table = self.inner[-1]
            table[1].append(table[2])
            table[2] = []
        elif word == "nestrow":
            if self.inner:
                table = self.inner[-1]
                table[0].append((table[1], list(self.cells_def)))
                table[1] = []
        elif word == "nestcell":
            # A cell of a table inside a table cell: FB2 has no tables in tables, so its text becomes
            # a paragraph of the outer cell, in order.
            had = self.para["intbl"]
            self.para["intbl"] = True
            self.end_paragraph()
            self.para["intbl"] = had
        elif word == "row":
            self.end_row()
        elif word == "trowd":
            self.cells_def = []
        elif word == "clmrg":
            self.cell_flags()[0] = True
        elif word == "clvmrg":
            self.cell_flags()[1] = True
        elif word == "cellx":
            horizontal, vertical, color = self.cell_flags()
            if len(self.cells_def) < MAX_CELLS:
                self.cells_def.append([horizontal, vertical, arg or 0, color])
            self.pending_flags = None
        elif word == "line":
            self.segments.append(("br",))
            self.count_pieces()
        elif word in SYMBOLS:
            self.add_text(SYMBOLS[word])
        elif word in ("ls", "ilvl") and arg is not None:
            para[word] = arg
        elif word == "titlepg":
            self.first_page = True
        elif word == "facingp":
            self.even_pages = True
        elif word == "clcbpat":
            self.cell_flags()[2] = arg
        elif word == "fs" and arg is not None:
            state["size"] = arg / 2
        elif word in ("cf", "highlight", "chcbpat"):
            state[{"cf": "fore", "highlight": "marker", "chcbpat": "back"}[word]] = arg
        elif word == "scaps":
            state["small"] = on
        elif word == "ansicpg" and arg:
            self.codepage = codepage(arg)
        elif word == "deff" and arg is not None:
            self.default_font = arg
        elif word == "lang" and arg in LANGUAGES:
            self.lang_counts[LANGUAGES[arg]] = self.lang_counts.get(LANGUAGES[arg], 0) + 1
        elif word == "mac":
            self.codepage = "mac_roman"
        elif word == "pc":
            self.codepage = "cp437"
        elif word == "pca":
            self.codepage = "cp850"

    def cell_flags(self):
        if self.pending_flags is None:
            self.pending_flags = [False, False, None]
        return self.pending_flags

    # ---------- what goes beyond FB2 (see book_extras) ----------
    def beyond(self, word, arg, dest):
        """Read the control word if it belongs to what only some results can hold; False if it is an ordinary one."""
        state = self.state
        if dest == "head":
            lines = state["lines"]
            if word == "par":
                lines.append(["", []])
                self.spend()
            elif word in ("pard", "ql", "qj", "qc", "qr"):
                lines[-1][0] = {"qc": "center", "qr": "right"}.get(word, "")
            elif word == "chpgn":
                lines[-1][1].append(("page",))
            elif word == "tab":
                lines[-1][1].append("\t")
            elif word in ("pict", "shp", "do", "footnote", "bkmkstart"):
                state["skip"] = True
            elif word == "fldrslt" and state["field"] is not None and state["field"].page:
                lines[-1][1].append((state["field"].page,))
                state["skip"] = True
            else:
                return word not in ("field", "fldinst", "uc", "f") and word not in SYMBOLS and word not in SKIPPED
            return True
        if dest == "annotation":
            comment = state["comment"]
            if word in ("atnref", "atndate"):
                state["part"] = word
            elif word in ("par", "line"):
                comment["lines"].append("")
                self.spend()
            elif word in ("pict", "footnote", "field"):
                state["skip"] = word != "field"
            else:
                return word not in ("fldinst", "uc", "f") and word not in SYMBOLS and word not in SKIPPED
            return True
        if dest == "colortbl":
            if word in ("red", "green", "blue") and arg is not None:
                color = self.color_now or [0, 0, 0]
                color[("red", "green", "blue").index(word)] = max(0, min(arg, 255))
                self.color_now = color
            return True
        if dest == "picprop":
            if word in ("sn", "sv"):
                state["part"] = word
                if word == "sn":
                    state["pict"]["name"] = ""
            return True
        if dest == "pict":
            if word == "picprop":
                state["dest"] = "picprop"
                state["part"] = None
            elif word in ("picwgoal", "pichgoal", "picscalex", "picscaley") and arg is not None:
                state["pict"][word] = arg
            else:
                return False
            return True
        if dest not in ("text", "footnote"):
            return False
        if word == "colortbl" and self.looks:
            state["dest"] = "colortbl"
        elif word in HEADS and extras.holds("heads"):
            if HEADS[word] in self.heads:  # the next part of the document has other ones
                state["skip"] = True
            else:
                state["dest"] = "head"
                state["lines"] = self.heads[HEADS[word]] = [["", []]]
        elif word in ("atrfstart", "atrfend", "atnauthor", "annotation") and extras.holds("comments"):
            if self.left_out() or state["discard"]:
                state["skip"] = True
            elif word == "annotation":
                state["dest"] = "annotation"
                state["part"] = None
                state["comment"] = {"lines": [""], "atnref": "", "atndate": ""}
            elif word == "atnauthor":
                state["dest"] = "atnauthor"
                self.comment_author = []
            else:
                state.update(dest="atrf", at=word.removeprefix("atrf"), ref=[])
        elif word in ("listtext", "pntext"):
            state["label"] = state["list"] = True
        elif word == "nesttableprops" and self.nests():
            state["outer_cells"] = self.cells_def
            self.cells_def, self.pending_flags = [], None
        elif word == "nonesttables" and self.nests():
            state["skip"] = True
        else:
            return False
        return True

    def text_beyond(self, text):
        """Take the text of a part that beyond() reads; False if it is ordinary text."""
        state = self.state
        dest = state["dest"]
        if dest == "head":
            state["lines"][-1][1].append(text)
        elif dest == "annotation":
            comment = state["comment"]
            if state["part"]:
                comment[state["part"]] += text
            else:
                comment["lines"][-1] += text
        elif dest == "atrf":
            state["ref"].append(text)
        elif dest == "atnauthor":
            self.comment_author.append(text)
        elif dest == "colortbl":
            for _ in range(min(text.count(";"), MAX_ENTRIES - len(self.colors))):
                self.colors.append("#%02x%02x%02x" % tuple(self.color_now) if self.color_now else None)
                self.color_now = None
        elif dest == "picprop":
            pict = state["pict"]
            if state["part"] == "sn" and len(pict["name"]) < 100:
                pict["name"] += text.strip()
            elif state["part"] == "sv" and pict.get("name") == "wzDescription" and len(pict["alt"]) < 2000:
                pict["alt"] += text
        elif dest == "fonttbl-entry":
            if len(self.font_names.get(self.font_now, "")) < 100:
                self.font_names[self.font_now] = self.font_names.get(self.font_now, "") + text
        elif state["label"] and dest in ("text", "footnote"):
            if not state["discard"] and not self.left_out():
                self.segments.append(("label", text))
        else:
            return False
        return True

    def comment_number(self, ref):
        """The number in the book of the comment that the file calls ref. Its text follows later in the file."""
        if ref not in self.comment_numbers:
            if len(self.comment_numbers) >= extras.MAX_COMMENTS:
                return 0
            self.comment_numbers[ref] = self.pictures.extras.comment("", "", [])
        return self.comment_numbers[ref]

    def end_comment(self, comment):
        ref = comment["atnref"].strip() or f"-{len(self.comment_numbers)}"
        number = self.comment_number(ref)
        if not number or number in self.filled:
            return
        date, value = "", comment["atndate"].strip()
        if re.fullmatch(r"\d{1,10}", value) and int(value):  # its parts in the bits of one number
            value = int(value)
            date = (f"{1900 + (value >> 20 & 0x1FF)}-{value >> 16 & 15:02d}-{value >> 11 & 31:02d}T"
                    f"{value >> 6 & 31:02d}:{value & 63:02d}:00")
        # The number is there already, for the marks before it.
        self.pictures.extras.set_comment(number, "".join(self.comment_author).strip(), date,
                                         [line.strip() for line in comment["lines"]])
        self.filled.add(number)
        self.segments.append(("mark", "here", number))

    def look(self):
        """The look of the text being read as a style sheet says it, or ""."""
        state = self.state
        found = []
        face = state["face"] if state["face"] is not None else self.default_font
        size = state["size"] or 12
        name = extras.family(self.font_names.get(face, "").strip().rstrip(";"))
        name = None if symbol_fonts.is_one(name) else name
        if name:
            found.append(f"font-family: '{name}'")
        found.append(f"font-size: {size:g}pt")
        fore = self.color_of(state["fore"])
        if fore:
            found.append(f"color: {fore}")
        back = self.color_of(state["marker"]) or self.color_of(state["back"])
        if back:
            found.append(f"background-color: {back}")
        if state["small"]:
            found.append("font-variant: small-caps")
        return "; ".join(found)

    def color_of(self, number):
        return self.colors[number] if number is not None and 0 < number < len(self.colors) else None

    def base_css(self):
        """The font and size of most of the text."""
        if not self.look_counts:
            return ""
        return max(self.look_counts, key=self.look_counts.get)

    def nests(self):
        return self.wanted and self.target is self.blocks and self.para["intbl"]

    def at_depth(self, depth):
        """Close the inner tables deeper than depth (1: the table of the text itself) and begin those missing."""
        while len(self.inner) > depth - 1:
            rows, row, cell = self.inner.pop()
            if cell:
                row.append(cell)
            if row:
                rows.append((row, []))
            table = self.table_element(rows)
            if len(table):
                (self.inner[-1][2] if self.inner else self.cell).append(table)
        while len(self.inner) < depth - 1:
            self.inner.append([[], [], []])

    def par_look(self):
        para = self.para
        return "; ".join(part for part in (
            f"text-align: {para['align']}" if para["align"] else "",
            f"margin-left: {para['li'] / 20:g}pt" if para["li"] else "",
            f"text-indent: {para['fi'] / 20:g}pt" if para["fi"] else "") if part)

    def list_label(self, segments):
        """Take the bullet or number out of segments: (its text, its place in a list or None)."""
        label = "".join(seg[1] for seg in segments if seg[0] == "label")
        if not label:
            return "", None
        item = extras.from_label(label, self.para["ilvl"], f"r{max(0, self.para['ls'])}")
        return (label.strip() + " " if item else label), item

    def symbol(self, ch):
        if self.state["skip"]:
            return
        if ch in "\\{}":
            self.add_text(ch)
        elif ch == "~":
            self.add_text("\u00a0")
        elif ch == "_":
            self.add_text("\u2011")
        elif ch == "-":
            pass  # a place where a word may be broken
        elif ch == "*":
            self.state["star"] = True
        elif ch in "\r\n":
            self.format("par", None)
        elif ch == "\t":
            self.add_text(" ")

    # ---------- drawings ----------
    def shape(self, word):
        """Read the control word of a drawing: its text and its picture are kept."""
        state = self.state
        if state["dest"] != "shape":
            if state["dest"] not in ("text", "footnote") or self.left_out() or state["discard"]:
                state["skip"] = True
                return
            state.update(dest="shape", shape={"name": "", "part": ""})
        elif word == "sp":  # one of its properties: a name and a value
            state["shape"] = {"name": "", "part": ""}
        elif word in ("sn", "sv"):
            state["shape"]["part"] = word
        elif word == "pict" and state["shape"]["name"] == "pib":  # the picture that it shows
            self.dest_pict(None)
        elif word in ("shptxt", "dptxbxtext"):
            self.around.append((self.target, self.segments, self.para, self.table, self.row, self.cell, self.inner,
                                self.cells_def, self.pending_flags, self.boxes))
            self.target, self.segments, self.para, self.boxes = [], [], self.new_para(), []
            self.table = self.row = self.cell = self.pending_flags = None
            self.inner, self.cells_def = [], []
            state.update(dest="footnote", box=True, b=False, i=False, u=False, s=False, sup=False, sub=False, **NO_LOOK)
        elif word in SKIPPED or word in ("pict", "footnote", "fonttbl", "stylesheet", "info"):
            state["skip"] = True

    def end_box(self):
        """The text of a text box is read: put it aside until the paragraph around the box ends."""
        self.end_paragraph()
        found = self.target
        (self.target, self.segments, self.para, self.table, self.row, self.cell, self.inner, self.cells_def,
         self.pending_flags, self.boxes) = self.around.pop()
        self.boxes += found

    # ---------- destinations ----------
    def dest_fonttbl(self, arg):
        self.state["dest"] = "fonttbl"

    def dest_stylesheet(self, arg):
        self.state["dest"] = "stylesheet"

    def dest_info(self, arg):
        self.state["dest"] = "info"

    def dest_footnote(self, arg):
        if self.left_out():
            self.state["skip"] = True
            return
        if self.state["dest"] == "footnote":
            self.add_text(" ")
            return  # a note inside a note, which Word does not have: its text stays in the note around it
        self.state["dest"] = "footnote"
        self.state.update(b=False, i=False, u=False, s=False, sup=False, sub=False, **NO_LOOK)
        number = len(self.notes) + 1
        self.notes.append((number, []))
        # A mark typed by hand before the note (such as "*") is left out: the note gets a number.
        if self.segments and self.segments[-1][0] == "text" and "sup" in self.segments[-1][2] and \
                len(self.segments[-1][1].strip()) <= 3 and not self.segments[-1][1].strip().isdigit():
            self.segments.pop()
        self.segments.append(("note", number))
        self.saved_target, self.saved_segments, self.saved_para = self.target, self.segments, self.para
        self.target = self.notes[-1][1]
        self.segments, self.para = [], self.new_para()

    def dest_pict(self, arg):
        if self.left_out():
            self.state["skip"] = True
            return
        self.state["dest"] = "pict"
        self.state["pict"] = {"kind": None, "hex": [], "bin": None, "alt": ""}

    def dest_field(self, arg):
        self.state["field"] = Field()

    def dest_fldinst(self, arg):
        self.state["dest"] = "fldinst"
        if self.state["field"] is None:
            self.state["field"] = Field()

    def dest_fldrslt(self, arg):
        field = self.state["field"]
        if field is None:
            return
        if field.toc:
            self.state["discard"] = True
        elif field.link:
            self.state["link"] = field.link

    @staticmethod
    def dest_info_field(word):
        def handler(self, arg):
            if self.state["dest"] == "info" or self.stack and self.stack[-1]["dest"] == "info":
                self.state["dest"] = "info"
                self.state["info"] = word
            else:
                self.state["skip"] = True
        return handler

    def field_instruction(self, field):
        inst = " ".join("".join(field.inst).split())
        m = re.match(r'^HYPERLINK\s+(?:\\l\s+)?"?([^"\s]+)"?(.*)$', inst, re.I)
        if m:
            target = m.group(1)
            if re.search(r'\\l\s+"?' + re.escape(target), inst) or not re.match(r"^[a-z][a-z0-9+.-]*:", target, re.I):
                if not re.match(r"^[a-z][a-z0-9+.-]*:", target, re.I):
                    target = "#" + target.lstrip("#")
            sub = re.search(r'\\l\s+"([^"]+)"', m.group(2))
            if sub and not target.startswith("#"):
                target += "#" + sub.group(1)
            field.link = target
        elif re.match(r"^TOC\b", inst, re.I):
            field.toc = True
        elif re.match(r"^(PAGE|NUMPAGES)\b", inst, re.I):
            field.page = "pages" if inst[:3].upper() == "NUM" else "page"

    def picture(self, pict):
        if pict is None or self.state["skip"] or self.state["discard"]:
            return
        if pict["kind"] not in ("pngblip", "jpegblip"):
            self.other_pictures += 1
            return
        data = pict["bin"]
        if data is None:
            hexa = re.sub(r"[^0-9a-fA-F]", "", "".join(pict["hex"]))
            try:
                data = binascii.unhexlify(hexa[:len(hexa) // 2 * 2])
            except (binascii.Error, ValueError):
                return
        name = self.pictures.add(data, "picture")
        if name:
            size = []
            for side, goal, scale in (("width", "picwgoal", "picscalex"), ("height", "pichgoal", "picscaley")):
                if self.wanted and 0 < pict.get(goal, 0) < 100000:
                    size.append(f"{side}: {pict[goal] / 20 * max(1, min(pict.get(scale, 100), 1000)) / 100:g}pt")
            self.segments.append(("img", name, "; ".join(size), " ".join(pict["alt"].split())))

    # ---------- text ----------
    def left_out(self):
        """True inside deleted text that is not kept, or text moved to another place."""
        return self.state["moved"] or self.state["deleted"] and not fb2_changes.kept()

    def add_text(self, text):
        state = self.state
        dest = state["dest"]
        if state["skip"]:
            return
        if self.high is not None:  # the first half of a character, never followed by its second half
            self.high = None
            text = "\ufffd" + text
        if self.wanted and self.text_beyond(text):
            return
        if dest == "fldinst":
            state["field"].inst.append(text)
        elif dest == "pict":
            state["pict"]["hex"].append(text)
        elif dest == "info":
            if state.get("info"):
                self.info[state["info"]].append(text)
        elif dest == "shape":
            if state["shape"]["part"] == "sn" and len(state["shape"]["name"]) < 100:
                state["shape"]["name"] += text.strip()
        elif dest == "fonttbl-entry":
            if len(self.font_names.get(self.font_now, "")) < 100:
                self.font_names[self.font_now] = self.font_names.get(self.font_now, "") + text
        elif dest == "bookmark":
            state["bookmark"].append(text)
        elif dest == "stylesheet-entry":
            if self.style_now is not None:
                self.style_now["name"].append(text)
        elif dest in ("text", "footnote"):
            if state["discard"] or self.left_out():
                return
            fmt = frozenset(k for k in ("b", "i", "u", "s", "sup", "sub") if state[k])
            if state["deleted"]:
                fmt |= {"s"}
            if self.looks:
                look = self.look()
                fmt |= {("look", look)}
                base = "; ".join(look.split("; ")[:2 if look.startswith("font-family") else 1])
                self.look_counts[base] = self.look_counts.get(base, 0) + len(text)
            self.segments.append(("text", text, fmt, state["link"]))
            self.count_pieces()

    def spend(self):
        if self.budget is not None:
            self.budget.spend()

    def count_pieces(self):
        if len(self.segments) > MAX_PIECES:
            raise TooManyElements(too_many("The document"))

    # ---------- paragraphs, tables ----------
    def style_of(self):
        return self.styles.get(self.para["style"], ("", None))

    def end_paragraph(self):
        boxes, self.boxes = self.boxes, []
        self.finish_paragraph()
        for el in boxes:
            if self.para["intbl"] and self.target is self.blocks:
                self.put_in_cell(el)
            elif self.target is self.blocks:
                self.end_table()
                self.target.append(("p", el))
            else:
                self.target.append(el)

    def put_in_cell(self, el):
        if self.table is None:
            self.table, self.row, self.cell = [], [], []
        if self.wanted:
            self.at_depth(self.para["itap"])
        (self.inner[-1][2] if self.inner else self.cell).append(el)

    def finish_paragraph(self):
        segments, para = self.segments, self.para
        self.segments = []
        if self.state["discard"]:
            return
        name, outline = self.style_of()
        if TOC_STYLE.match(name or ""):
            return
        label, item = self.list_label(segments)
        el = self.paragraph_element(segments, label, item)
        if el is None:
            return
        if self.budget is not None:
            self.budget.spend(sum(1 for _ in el.iter()))
        if self.wanted and self.par_look():
            el.set("style", self.par_look())
        if para["intbl"] and self.target is self.blocks:
            self.put_in_cell(el)
            return
        if self.target is self.blocks:
            self.end_table()
        level = para["outline"] if para["outline"] is not None else outline
        heading = HEADING_STYLE.match(name or "")
        if self.target is self.blocks and (level is not None and 0 <= level < 9 or heading):
            el.tag = "h%d" % min(6, (level + 1) if level is not None and 0 <= level < 9 else int(heading.group(1)))
            etree.strip_tags(el, "strong")  # headings are bold by their style
            el.attrib.pop("style", None)
            self.target.append(("h", el))
        elif self.target is self.blocks and TITLE_STYLE.match(name or ""):
            etree.strip_tags(el, "strong")
            el.attrib.pop("style", None)
            self.target.append(("title", el))
        elif self.target is self.blocks and (QUOTE_STYLE.search(name or "") or para["li"] >= 500 and
                not self.wanted and para["fi"] >= 0 and not re.match(r"^\s*([•·\-–—*▪◦]|\d{1,3}[.)])\s", el.text_content())):
            # A quote by its style, or a paragraph set in from the left that is no list entry (which only a result
            # that can hold no indents needs as a quote).
            self.target.append(("quote", el))
        else:
            if SUBTITLE_STYLE.match(name or ""):
                el.set("class", "subtitle")
            if para["align"] and not self.wanted:
                el.set("style", f"text-align: {para['align']}")
            self.target.append(("p", el) if self.target is self.blocks else el)

    def paragraph_element(self, segments, label="", item=None):
        """The paragraph made of segments, as a <p> element."""
        p = lxml_html.Element("p")
        has = False
        anchors = []
        node_stack = [(p, frozenset(), None)]  # (element, formats, link)
        tags = {"b": "strong", "i": "em", "u": "u", "s": "s", "sup": "sup", "sub": "sub"}

        def append_text(text):
            el = node_stack[-1][0]
            last = next(reversed(el), None)  # not len(el): lxml counts the children one by one
            if last is not None:
                last.tail = (last.tail or "") + text
            else:
                el.text = (el.text or "") + text

        def open_for(fmt, link):
            # Close what no longer applies, then open what is new.
            while len(node_stack) > 1 and (not node_stack[-1][1] <= fmt or node_stack[-1][2] != link):
                node_stack.pop()
            el, have, have_link = node_stack[-1]
            if link and have_link != link:
                a = lxml_html.Element("a", href=link)
                el.append(a)
                node_stack.append((a, have, link))
                el, have_link = a, link
            for key in ("b", "i", "u", "s", "sup", "sub"):
                if key in fmt and key not in have:
                    child = lxml_html.Element(tags[key])
                    el.append(child)
                    have = have | {key}
                    node_stack.append((child, have, have_link))
                    el = child
            look = next((entry for entry in fmt if isinstance(entry, tuple)), None)
            if look is not None and look not in have:
                child = lxml_html.Element("span", style=look[1])
                el.append(child)
                node_stack.append((child, have | {look}, have_link))

        if item is not None:
            p.set(ITEM, str(item))
            mark = lxml_html.Element("span", {MARK: "label"})
            mark.text = label
            p.append(mark)
        elif label:
            append_text(label)
        pieces = joined_text(segments)
        if len(pieces) > MAX_ELEMENTS:
            raise TooManyElements(too_many("The document"))
        for seg in pieces:
            fb2_cancel.check()
            kind = seg[0]
            if kind == "text":
                if not seg[1]:
                    continue
                open_for(seg[2], seg[3])
                append_text(seg[1])
                has = has or bool(seg[1].strip())
            elif kind == "br":
                open_for(frozenset(), None)
                node_stack[-1][0].append(lxml_html.Element("br"))
            elif kind == "img":
                open_for(frozenset(), None)
                node_stack[-1][0].append(lxml_html.Element("img", src=seg[1], alt=seg[3]))
                if seg[2]:
                    node_stack[-1][0][-1].set("style", seg[2])
                has = True
            elif kind == "note":
                open_for(frozenset(), None)
                a = lxml_html.Element("a", href=f"#rtfnote{seg[1]}")
                a.set(f"{{{EPUB_NS}}}type", "noteref")
                a.text = str(seg[1])
                node_stack[-1][0].append(a)
                has = True
            elif kind == "mark" and seg[2]:
                open_for(frozenset(), None)
                node_stack[-1][0].append(lxml_html.Element("span", {MARK: f"comment {seg[2]} {seg[1]}"}))
            elif kind == "anchor":
                anchors.append(seg[1])
        if not has:
            return None
        if anchors:
            p.set("id", anchors[0])
            for extra in anchors[1:]:
                p.insert(0, lxml_html.Element("a", id=extra))
        return p

    def end_cell(self):
        if self.target is not self.blocks:  # a table inside a note: its cells become paragraphs
            self.end_paragraph()
            return
        had = self.para["intbl"]
        self.para["intbl"] = True
        self.end_paragraph()
        self.para["intbl"] = had
        if self.table is None:
            self.table, self.row, self.cell = [], [], []
        self.at_depth(1)
        if self.budget is not None:
            self.budget.spend()
        self.row.append(self.cell)
        self.cell = []

    def end_row(self):
        if self.table is None:
            return
        if self.cell:
            self.row.append(self.cell)
        if self.budget is not None:
            self.budget.spend()
        self.table.append((self.row, list(self.cells_def)))
        self.row, self.cell = [], []

    def end_table(self):
        if not self.table:
            self.table = None
            return
        if self.row:
            self.table.append((self.row, list(self.cells_def)))
        self.at_depth(1)
        table = self.table_element(self.table)
        self.table, self.row, self.cell = None, None, None
        if len(table):
            self.blocks.append(("table", table))

    def table_element(self, rows):
        """The HTML table made of rows: [(cells of paragraphs, the flags of each cell)]."""
        table = lxml_html.Element("table")
        # The columns of the whole table: every right edge of a cell in any row. A cell that reaches
        # over several of them is a joined cell.
        edges = sorted({f[2] for _, flags in rows for f in flags})
        above = {}  # column -> the cell that a vertically joined cell below belongs to
        for cells, flags in rows:
            tr = lxml_html.Element("tr")
            last = None
            column = 0
            for n, paragraphs in enumerate(cells):
                horizontal, vertical, right, color = flags[n] if n < len(flags) else (False, False, None, None)
                span = 1
                if right is not None and edges:
                    span = max(1, bisect_right(edges, right) - column)
                if horizontal and last is not None:
                    last.set("colspan", str(int(last.get("colspan", "1")) + span))
                    column += span
                    continue
                if vertical and column in above:
                    top = above[column]
                    top.set("rowspan", str(int(top.get("rowspan", "1")) + 1))
                    column += span
                    continue
                td = lxml_html.Element("td")
                if span > 1:
                    td.set("colspan", str(span))
                if self.color_of(color):
                    td.set("style", "background-color: " + self.color_of(color))
                for p in paragraphs:
                    td.append(p)
                tr.append(td)
                above[column] = td
                last = td
                column += span
            table.append(tr)  # a row without cells of its own is left out later, and the spans adjusted
        return table

    # ---------- the result ----------
    def body(self):
        body = lxml_html.Element("body")
        if self.base_css():
            body.set("style", self.base_css())
        for kind in ("header", "footer") if self.heads else ():  # pages of a kind of their own without a text for it
            for page in ("first", "even"):
                self.heads.setdefault((kind, page), [["", []]])
        for (kind, page), lines in self.heads.items():
            if page == "default" or page == "first" and self.first_page or page == "even" and self.even_pages:
                while len(lines) > 1 and not lines[-1][1]:  # the end of the last paragraph is no new line
                    lines.pop()
                self.pictures.extras.head(kind, page, lines)
        for number in [n for n in self.pictures.extras.comments if n not in self.filled]:
            del self.pictures.extras.comments[number]
        quote = None
        for kind, el in self.blocks:
            if kind == "quote":
                if quote is None:
                    quote = lxml_html.Element("blockquote")
                    body.append(quote)
                quote.append(el)
                continue
            quote = None
            if kind == "title":
                el.tag = "h1"
                el.set("class", "book-title")
            body.append(el)
        for number, paragraphs in self.notes:
            aside = lxml_html.Element("aside", id=f"rtfnote{number}")
            aside.set(f"{{{EPUB_NS}}}type", "footnote")
            for p in paragraphs:
                aside.append(p)
            if not len(aside):
                aside.append(lxml_html.Element("p"))
                aside[0].text = " "
            body.append(aside)
        return body

    def details(self):
        def text(key):
            return " ".join("".join(self.info[key]).split())
        authors = [a.strip() for a in re.split(r"[;,]", text("author")) if a.strip()]
        lang = max(self.lang_counts, key=self.lang_counts.get) if self.lang_counts else ""
        return {"title": text("title"), "authors": authors, "language": lang,
                "description": text("doccomm"),
                "subjects": [k.strip() for k in re.split(r"[;,]", text("keywords")) if k.strip()][:20]}


DESTINATIONS = {
    "fonttbl": Reader.dest_fonttbl,
    "stylesheet": Reader.dest_stylesheet,
    "info": Reader.dest_info,
    "footnote": Reader.dest_footnote,
    "pict": Reader.dest_pict,
    "field": Reader.dest_field,
    "fldinst": Reader.dest_fldinst,
    "fldrslt": Reader.dest_fldrslt,
}
for _word in INFO_FIELDS:
    DESTINATIONS[_word] = Reader.dest_info_field(_word)


def rtf_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the RTF file src."""
    raw = read_document(src, data)
    if not raw.lstrip()[:5] == b"{\\rtf":
        raise DocumentError(f"{src} is not an RTF file.")
    pictures = Pictures()
    reader = Reader(raw.decode("latin-1"), pictures, ElementBudget(src))
    reader.run()
    body = reader.body()
    info = reader.details()
    first = next((el for el in body if isinstance(el.tag, str)), None)
    if not info["title"] and first is not None and first.tag == "p" and "center" in (first.get("style") or "") \
            and len(first) == 1 and first[0].tag == "strong" and not (first.text or "").strip() \
            and not (first[0].tail or "").strip() and len(first.text_content()) <= 150:
        # A title in bold in the middle of the line, with the authors' names under it (as Pandoc writes).
        info["title"] = " ".join(first.text_content().split())
        body.remove(first)
        while len(body) and body[0].tag == "p" and "center" in (body[0].get("style") or "") and \
                looks_like_names(" ".join(body[0].text_content().split())):
            info["authors"] = info["authors"] + split_names(" ".join(body[0].text_content().split()))
            body.remove(body[0])
    # The title paragraph after the cover picture, with the authors' names centred under it (as this
    # program writes them).
    title = next((el for el in body if isinstance(el.tag, str) and
                  (el.text_content().strip() or next(el.iter("img"), None) is None)), None)
    if title is not None and title.tag == "h1" and "book-title" in (title.get("class") or ""):
        nxt = title.getnext()
        if nxt is not None and nxt.tag == "p" and "center" in (nxt.get("style") or "") and \
                looks_like_names(" ".join(nxt.text_content().split())):
            if not info["authors"]:
                info["authors"] = split_names(" ".join(nxt.text_content().split()))
            body.remove(nxt)
    tidy(body, info, pictures, Path(src).stem)
    for el in body.iter("h1"):
        el.attrib.pop("class", None)
    if not body.text_content().strip() and not pictures.files:
        raise DocumentError(f"{src} has no text to convert.")
    if reader.other_pictures:
        pictures.other += reader.other_pictures
    root, warnings = page_book(src, body, info, pictures, version, labels, "RTF file")
    return root, fb2_encoding.replaced_note(reader.lost) + warnings
