"""HTML (.html) output for fb2_to_docx.

The whole book becomes one web page that any browser opens: the cover, the title, a table of
contents with clickable entries, the chapters, and the notes at the end with links there and back.
Pictures are stored inside the page itself, so the single .html file can be copied, sent or
opened anywhere. The page is built with the same code as the program's own EPUB books.
"""
import base64
import re
from xml.sax.saxutils import escape

from fb2_epub import EpubWriter, attr, nested
from fb2_to_docx import DEFAULT_FONT_SIZE, TOC_LABELS, full_name
from zip_limits import PictureCopies

STYLE = """\
body { max-width: 42em; margin: 2em auto; padding: 0 1em; line-height: 1.45; %FONT% }
p { margin: 0; text-indent: 1.5em; text-align: justify; hyphens: auto; -webkit-hyphens: auto; }
h1, h2, h3, h4, h5, h6 { text-align: center; margin: 1.6em 0 0.8em; hyphens: manual; }
h1 { font-size: 1.6em; } h2 { font-size: 1.35em; } h3 { font-size: 1.15em; } h4, h5, h6 { font-size: 1em; }
h1.book-title { font-size: 2em; margin-top: 1em; }
p.authors { text-align: center; text-indent: 0; font-size: 1.25em; margin: 1em 0 2em; }
p.subtitle, p.poem-title { text-align: center; text-indent: 0; font-weight: bold; margin: 0.8em 0; }
p.text-author, p.date { text-align: right; text-indent: 0; font-style: italic; }
p.empty-line { text-indent: 0; }
blockquote { margin: 1em 0 1em 2em; }
blockquote.epigraph { margin-left: 35%; font-size: 0.95em; }
div.poem { margin: 1em 0 1em 2em; }
div.stanza { margin-bottom: 1em; }
p.v { text-indent: 0; text-align: left; }
div.image { text-align: center; margin: 1em 0; text-indent: 0; }
div.image img { max-width: 100%; }
img.inline { height: 1em; }
table { border-collapse: collapse; margin: 1em auto; }
td, th { border: 1px solid #888; padding: 0.2em 0.4em; vertical-align: top; }
td p, th p { text-indent: 0; text-align: left; }
a.noteref { vertical-align: super; font-size: 0.75em; text-decoration: none; }
aside { margin: 0.8em 0; }
aside p { text-indent: 0; }
aside > p:first-child { float: left; margin-right: 0.5em; }
aside::after { content: ""; display: block; clear: both; }
p.info { text-indent: 0; text-align: left; }
div.cover { text-align: center; margin-bottom: 2em; }
div.cover img { max-width: 100%; max-height: 70vh; }
nav.toc { margin: 2em 0; }
nav.toc ol { list-style: none; padding-left: 1.5em; }
nav.toc > ol { padding-left: 0; }
nav.toc li { margin: 0.2em 0; }
%LINKS%
%BREAKS%
"""
PLAIN_LINKS = "nav.toc a { color: inherit; text-decoration: none; }\nnav.toc a:hover { text-decoration: underline; }"
BLUE_LINKS = "nav.toc a { color: #0563C1; text-decoration: underline; }"


class HtmlWriter(EpubWriter):
    """The EPUB writer, but all its pages go into one web page with the pictures inside."""

    @property
    def current(self):
        return ""  # one page: every link points inside it

    @current.setter
    def current(self, value):
        pass

    def plan(self):
        pages = super().plan()
        self.ids = {key: ("", value) for key, (_, value) in self.ids.items()}
        return pages

    def picture(self, el):
        name = super().picture(el)
        if not name:
            return None
        # A mark stands for the picture in the page text; write_html puts the picture's data there while
        # writing the file, so the page is never held in memory with all its pictures written out.
        # (Zero characters cannot occur in a book's text: XML does not allow them.)
        return f"\0{name}\0"

    def contents(self):
        entries = [e for e in self.toc if e[3]]  # the notes heading has no place to link to
        if not self.options.toc or not entries:
            return ""
        label = TOC_LABELS.get(self.short_lang, "Contents")
        return (f'<nav class="toc"><h1>{escape(label)}</h1>'
                + nested(entries, lambda name, hid: "#" + hid) + "</nav>")

    def page(self):
        self.build_pages()
        parts, contents_done = [], False
        for name, _, html in self.pages:
            if not contents_done and (html.startswith("<section") or name.startswith("notes")):
                parts.append(self.contents())
                contents_done = True
            parts.append(html)
        if not contents_done:
            parts.append(self.contents())
        body = "\n".join(p for p in parts if p)
        body = re.sub(r' epub:type="[^"]*"', "", body)
        font = f'font-family: "{self.options.font}", serif;' if self.options.font else ""
        if self.options.font_size != DEFAULT_FONT_SIZE:
            font += f" font-size: {self.options.font_size:g}pt;"
        breaks = ""
        if self.options.page_breaks:
            heads = ", ".join(f"h{n}" for n in range(1, min(self.options.page_breaks, 6) + 1))
            breaks = f"@media print {{ {heads} {{ break-before: page; }} h1.book-title {{ break-before: auto; }} }}"
        style = (self.css(STYLE).replace("%FONT%", font).replace("%BREAKS%", breaks)
                 .replace("%LINKS%", BLUE_LINKS if self.options.blue_links else PLAIN_LINKS))
        lang = "" if self.lang == "und" else f" lang={attr(self.lang)}"
        names = [n for n in map(full_name, self.details["authors"]) if n]
        authors = f'<meta name="author" content={attr(", ".join(names))}>\n' if names else ""
        return (f"<!DOCTYPE html>\n<html{lang}{self.side}>\n<head>\n<meta charset=\"utf-8\">\n"
                '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
                f"<title>{escape(self.details['title'] or 'Book')}</title>\n{authors}"
                f"<style>\n{style}</style>\n</head>\n<body>\n{body}\n</body>\n</html>\n")


PICTURE_MARK = re.compile("\0([^\0]*)\0")
CHUNK = 3 * 1024 * 1024  # bytes of a picture turned into base64 text at a time


def write_html(root, out, options):
    """Write the book as one web page to out; return warnings in plain words."""
    writer = HtmlWriter(root, options)
    text = writer.page()
    pictures = {name: (media_type, data) for name, media_type, data in writer.image_files}
    copies = PictureCopies("HTML")
    for mark in PICTURE_MARK.finditer(text):  # before anything is written
        copies.add(mark.group(1), len(pictures[mark.group(1)][1]))
    with open(out, "w", encoding="utf-8", newline="\r\n") as f:
        pos = 0
        for mark in PICTURE_MARK.finditer(text):
            f.write(text[pos:mark.start()])
            media_type, data = pictures[mark.group(1)]
            f.write(f"data:{media_type};base64,")
            for start in range(0, len(data), CHUNK):
                f.write(base64.b64encode(data[start:start + CHUNK]).decode("ascii"))
            pos = mark.end()
        f.write(text[pos:])
    return writer.warnings
