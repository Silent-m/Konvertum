"""The program's own writer of Kobo books (.kepub.epub) for fb2_to_docx.

A Kobo book ("KEPUB") is an EPUB book with marks of Kobo's own: every sentence and every picture stands in a numbered
<span class="koboSpan">, by which the reader keeps the reading position, bookmarks and highlights, and the text of each
page stands in two <div> elements, which the reader lays out in columns. The name has to end in .kepub.epub: with it the
Kobo opens the book in its own reading program, and without it in the older one for EPUB books.

The pages are those of this program's EPUB books (see fb2_epub). The layout of the marks follows Kobo's own books as
kepubify, a free converter of EPUB books, describes them, and Kobo's guidelines for publishers.
"""
import dataclasses
import re
from xml.sax.saxutils import escape

from lxml import etree

import fb2_cancel
from fb2_epub import EpubWriter
from fb2_to_docx import full_name, local, to_png_or_jpeg

XMLNS_EPUB = "http://www.idpf.org/2007/ops"
# A sentence ends with its closing signs and the spaces after them; Chinese and Japanese ones need no space. A space
# that does not break ("г. Москва") ends nothing.
SENTENCE = re.compile(r"""[.!?…]["'”’“…»)\]]*[ \t\r\n]+|[。！？．]+[」』”’）]*[ \t\r\n]*""")
NEW_PART = {"p", "ol", "ul", "table", "h1", "h2", "h3", "h4", "h5", "h6", "img"}  # the first number grows with them
UNMARKED = {"math", "svg", "pre", "script", "style"}
EMPTY = {"br", "img", "hr", "col"}  # elements that never have an end tag
FIRST_PAGE = 200  # letters; more than this is not a cover or a title page
# The reader's own settings decide the line spacing and the margins.
STYLE = """\
#book-inner { margin-top: 0; margin-bottom: 0; }
section, aside { display: block; }
h1, h2, h3, h4, h5, h6, td, th { -webkit-hyphens: none; hyphens: none; }
"""


def sentences(text):
    """text cut after each sentence."""
    ends = [m.end() for m in SENTENCE.finditer(text)]
    if not ends or ends[-1] < len(text):
        ends.append(len(text))
    return [text[start:end] for start, end in zip([0] + ends, ends)]


class Marks:
    """Puts the numbered marks into one page."""

    def __init__(self):
        self.part = self.number = 0
        self.new_part = True

    def mark(self):
        if self.new_part:
            self.part, self.number, self.new_part = self.part + 1, 0, False
        self.number += 1
        return etree.Element("span", {"class": "koboSpan", "id": f"kobo.{self.part}.{self.number}"})

    def marked(self, text, parent):
        """The marks that hold text, which stands in the element parent; none for the space between two blocks."""
        if not text or parent.tag != "p" and not text.strip():
            return []
        marks = []
        for sentence in sentences(text):
            marks.append(self.mark())
            marks[-1].text = sentence
        return marks

    def add(self, body):
        skipped = None  # the element that is being passed over
        for event, el in list(etree.iterwalk(body, events=("start", "end"))):
            if event == "start" and skipped is None:
                if local(el.tag) in UNMARKED or el.tag == "ruby":
                    skipped = el
                    continue
                self.new_part = self.new_part or el.tag in NEW_PART
                marks = self.marked(el.text, el)
                if marks:
                    el.text = None
                    el[:0] = marks
                elif el.text is None and not len(el) and el.tag not in EMPTY:
                    el.text = ""  # written as <p></p>, not as <p/>
            elif event == "end" and (skipped is None or skipped is el):
                skipped = None
                if el is body:
                    continue
                parent, tail, last = el.getparent(), el.tail, el
                if el.tag in ("img", "ruby"):
                    el.tail = None
                    last = self.mark()
                    parent.replace(el, last)
                    last.append(el)
                    last.tail = tail
                marks = self.marked(tail, parent)
                if marks:
                    last.tail = None
                    for mark in marks:
                        last.addnext(mark)
                        last = mark


class KoboWriter(EpubWriter):
    def __init__(self, root, options):
        super().__init__(root, dataclasses.replace(options, epub_spacing="reader"))

    def style(self):
        return super().style().replace("body { margin: 0 2%;", "body { margin: 0;") + STYLE

    def build_pages(self):
        super().build_pages()
        self.first_page()
        renamed = self.cover_as_png()
        pages = []
        for name, title, html in self.pages:
            fb2_cancel.check()
            body = etree.fromstring(f'<body xmlns:epub="{XMLNS_EPUB}">{html}</body>'.encode("utf-8"),
                                    etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))
            for img in body.iter("img"):
                img.set("src", renamed.get(img.get("src"), img.get("src")))
            Marks().add(body)
            body.text = body.text or ""
            text = etree.tostring(body, encoding="unicode")
            text = text[text.index(">") + 1:text.rindex("</body>")]
            pages.append((name, title, f'<div id="book-columns"><div id="book-inner">{text}</div></div>'))
        self.pages = pages

    def first_page(self):
        """The Kobo shows the first page of a book without margins, as a cover: ordinary text must not be there."""
        if self.pages:
            name, _, html = self.pages[0]
            text = re.sub(r"<[^>]*>", "", html)
            if name in ("cover.xhtml", "title.xhtml") or len(text) <= FIRST_PAGE and "<table" not in html:
                return
        html = ""
        if self.options.title_page:
            html = f'<h1 class="book-title">{escape(self.details["title"])}</h1>'
            authors = ", ".join(n for n in map(full_name, self.details["authors"]) if n)
            if authors:
                html += f'<p class="authors">{escape(authors)}</p>'
        self.pages.insert(0, ("first.xhtml", self.details["title"], html))

    def cover_as_png(self):
        """Kobo does not show a GIF picture as a cover, so it becomes a PNG picture. {old name: new name}."""
        for n, (name, _, data) in enumerate(self.image_files):
            if name == self.cover and name.endswith(".gif"):
                png, _ = to_png_or_jpeg(data)  # a GIF picture never becomes JPEG
                if png is not None:
                    self.cover = name[:-len("gif")] + "png"
                    self.image_files[n] = (self.cover, "image/png", png)
                    return {name: self.cover}
        return {}


def write_kobo(root, out, options):
    """Write the book as a Kobo book (.kepub.epub) to out; return warnings in plain words."""
    return KoboWriter(root, options).write(out)
