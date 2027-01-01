# Konvertum

Konvertum is a free e-book and document converter for Windows and Linux. It works offline (it connects to the internet only when you ask it to check for updates), needs no other program, and converts files between many formats while keeping their chapters, footnotes, pictures, tables and table of contents. In its settings you can choose the text encoding by hand, tidy up dashes and spaces, keep text deleted with Track Changes, reduce large pictures and compose your own file names. The interface is in English and Russian, and there is a command line too.

| Format                                            | Reads | Writes |
| ------------------------------------------------- | ----- | ------ |
| FB2 e-books (`.fb2`, `.fb2.zip`)                  | yes   | yes    |
| FB3 e-books (`.fb3`)                              | yes   | —      |
| EPUB e-books (`.epub`)                            | yes   | yes    |
| Kobo e-books (`.kepub.epub`)                      | yes   | yes    |
| Kindle e-books (`.mobi`, `.prc`, `.azw`, `.azw3`) | yes   | yes    |
| Comic books (`.cbz`)                              | yes   | —      |
| Word (`.docx`, `.docm`, `.dotx`, `.dotm`)         | yes   | yes    |
| Old Word (`.doc`, `.dot`, Word 97 to 2003)        | yes   | —      |
| OpenDocument text (`.odt`, LibreOffice)           | yes   | yes    |
| RTF (`.rtf`)                                      | yes   | yes    |
| PDF (`.pdf`)                                      | yes   | yes    |
| Plain text (`.txt`)                               | yes   | yes    |
| Web pages (`.html`, `.htm`)                       | yes   | yes    |
| Markdown (`.md`)                                  | yes   | yes    |

Any file that Konvertum reads can be converted to any other format that it writes. Every conversion goes through FB2, the Russian e-book format the program started with: the file is first turned into an FB2 book, and that book is then written in the chosen format, with the same settings for every format (table of contents, page breaks, font, paper size and others). Many books can be converted at once, from a list of files or a whole folder.

EPUB, Word, ODT, RTF and web page files can contain things that FB2 has no place for. Konvertum keeps them if the chosen format can show them (MD is Markdown):

| What is kept                 | EPUB, HTML | DOCX, ODT | RTF     | PDF | FB2, TXT, MD |
| ---------------------------- | ---------- | --------- | ------- | --- | ------------ |
| Formulas                     | yes        | yes       | yes     | yes | as text      |
| Underline, centring, indents | yes        | yes       | yes     | yes | no           |
| Lists                        | yes        | yes       | yes     | yes | as text      |
| Lists and tables in cells    | yes        | yes       | yes     | yes | as text      |
| Picture sizes                | yes        | yes       | yes     | yes | no           |
| Picture descriptions         | yes        | yes       | yes     | no  | FB2, MD      |
| Comments, headers, footers   | no         | yes       | yes     | yes | no           |
| Colours, fonts, text sizes   | yes        | yes       | yes     | yes | no           |

"As text" means: a formula in one line of text, a list with its bullets and numbers as text, and the lists, tables and paragraphs in a table cell as plain text. Colours (also of table cells), fonts and text sizes are kept from Word, ODT and RTF files, from PDF files that become DOCX, ODT or RTF files, and from web pages and e-books if that is chosen in Settings.

Files made in word processors also keep their layout: tab stops, page breaks, the spacing of lines and paragraphs, the column widths, row heights and lines of tables, landscape pages and columns of text. A picture that stands in a paragraph of its own stays at the left, in the middle or at the right, with its indent. Headers and footers keep their tables, pictures and, unless you choose otherwise in Settings, the colours, fonts and sizes of their text. The colour and thickness of frames and lines, borders round the page, large pale words across the page such as DRAFT, and endnotes with their numbering, at the end of the document or of each section, are kept too. The paper size and margins are those of the document, unless you choose others in Settings or untick **Paper size and margins as in the document** there. Headings keep their levels, a document gets page numbers only if it has its own, and DOCX and ODT results divide words at the ends of lines only if the document does. The title and authors stored in the details of a document go into the details of the result; no lines are added to its text. E-books show the text in one column, and the spacing and the pages are left to the e-reader.

In PDF files, a small yellow icon marks the place of a comment; click it to read the comment. PDF files made with LibreOffice have the headers and footers but not the comments.

The converter says how many comments were left out, and how many formulas were written as text.

## Download

Ready-to-run programs that need no Python are on the [Releases](https://github.com/Silent-m/Konvertum/releases) page, under **Assets**:

- **Windows:** `Konvertum.exe`. It is not code-signed, so Windows SmartScreen may show "Windows protected your PC". Click **More info**, then **Run anyway**.
- **Linux:** `Konvertum`. Not every version has it: take the newest one that does. Make it executable once with `chmod +x Konvertum`, then start it.

No other program is needed: this program makes EPUB, Kobo (KEPUB), Kindle (AZW3), DOCX, ODT, RTF, PDF, TXT, HTML and Markdown files itself. [LibreOffice](https://www.libreoffice.org/) is needed only if you choose it in Settings to make EPUB, RTF or PDF files.

## Requirements

- Python 3.11 or newer
- [python-docx](https://python-docx.readthedocs.io/) 1.1 or newer
- [Pillow](https://python-pillow.org/) 10.3 or newer, for pictures in formats Word cannot show directly (such as WebP) and for pictures that are cut off. Without it, such pictures are left out.
- [ReportLab](https://www.reportlab.com/opensource/) 5.1 or newer, for PDF files made by this program itself (the default)
- [rl_accel](https://pypi.org/project/rl-accel/) 0.9 or newer, ReportLab's own speed-up (optional: without it PDF files are exactly the same, only slower to make)
- [Markdown](https://python-markdown.github.io/) 3.4 or newer, for reading Markdown (`.md`) files
- [pypdfium2](https://pypi.org/project/pypdfium2/) 5.16 or newer, for reading PDF files. It holds PDFium, the PDF part of the Chrome browser; use the newest version, because it often brings security fixes.
- [LibreOffice](https://www.libreoffice.org/), only if `--rtf-maker libreoffice`, `--pdf-maker libreoffice` or `--epub-maker libreoffice` is chosen
- tkinter, only for the graphical interface. It is included with Python on Windows and macOS. On Linux you may need to install it separately, for example `sudo apt install python3-tk`.

```
pip install -r requirements.txt
```

`requirements.txt` names the exact versions the program is tested and built with.

## Usage

The graphical interface is the easiest way (see **Interface** below). On the command line, the program is `fb2_to_docx.py` (the name it had when it only converted FB2 to Word):

```
python fb2_to_docx.py book.fb2                # writes book.docx
python fb2_to_docx.py book.fb2.zip            # zipped input is supported
python fb2_to_docx.py stories.zip -o out      # a zip with several FB2, EPUB or Kindle books: each becomes its own file
python fb2_to_docx.py book.fb2 out/my.docx    # explicit output path
python fb2_to_docx.py book.fb2 book.pdf       # the output extension sets the format
python fb2_to_docx.py book.fb2 book.epub      # e-book for readers and phones
python fb2_to_docx.py book.fb2 book.kepub.epub  # FB2 book to a Kobo book
python fb2_to_docx.py book.fb2 book.azw3      # FB2 book to a Kindle book
python fb2_to_docx.py book.fb2 book.odt       # OpenDocument text, LibreOffice Writer's own format
python fb2_to_docx.py book.fb2 book.txt       # plain text
python fb2_to_docx.py book.fb2 book.html      # one web page, pictures inside
python fb2_to_docx.py book.fb2 book.md        # Markdown, pictures in the folder book_files
python fb2_to_docx.py novel.epub             # EPUB book to novel.fb2
python fb2_to_docx.py novel.epub novel.docx  # EPUB book to Word (or .rtf, .pdf, .txt, .html, .md)
python fb2_to_docx.py novel.mobi             # Kindle book (.mobi, .prc, .azw, .azw3) to novel.fb2
python fb2_to_docx.py novel.prc novel.epub   # Kindle book to EPUB (or .docx, .rtf, .pdf, .txt, .html, .md)
python fb2_to_docx.py comic.cbz comic.pdf    # comic book to PDF, one picture per page
python fb2_to_docx.py story.docx             # Word file to story.fb2
python fb2_to_docx.py story.docx story.pdf   # Word file to PDF (or .epub, .odt, .rtf, .txt, .html, .md)
python fb2_to_docx.py report.odt             # OpenDocument text to report.fb2
python fb2_to_docx.py book.rtf book.docx     # RTF to Word, through FB2
python fb2_to_docx.py article.pdf            # PDF file to article.fb2
python fb2_to_docx.py article.pdf article.docx  # PDF file to Word (or .epub, .odt, .rtf, .txt, .html, .md)
python fb2_to_docx.py book.txt               # plain text to book.fb2; chapters and encoding are detected automatically
python fb2_to_docx.py page.html              # web page to page.fb2
python fb2_to_docx.py notes.md notes.epub    # Markdown to EPUB (or any other format)
python fb2_to_docx.py -f rtf book.fb2         # writes book.rtf
python fb2_to_docx.py --no-footnotes book.fb2  # notes stay a section at the end
python fb2_to_docx.py --no-toc book.fb2        # no table of contents
python fb2_to_docx.py --toc always report.docx report.pdf   # a table of contents in every file with headings (auto, always or never)
```

If you don't give an output path, the output file is written next to the input. The `.fb2` and `.zip` extensions are removed from the name.

#### Settings

Without any options, documents keep their look, and an e-book gets a title page. An e-book gets a table of contents if it has at least three headings; a document gets one only if it had one itself. EPUB, RTF and PDF files are made by the program itself, unless you choose LibreOffice.

```
python fb2_to_docx.py --toc-levels 1 book.fb2      # contents lists only chapters (1, 2, 3 or all; default 3)
python fb2_to_docx.py --page-breaks 1 book.fb2     # each chapter starts on a new page (never, 1, 2, 3 or all)
python fb2_to_docx.py --no-pictures book.fb2       # leave out all pictures, the cover included
python fb2_to_docx.py --no-title-page book.fb2     # leave out the cover, and the title and authors at the start of an e-book
python fb2_to_docx.py --no-headers report.docx report.pdf   # leave out headers, footers and page numbers
python fb2_to_docx.py --no-comments report.docx report.pdf  # leave out comments
python fb2_to_docx.py --notes end book.fb2 book.docx        # notes all together at the end (or: page, document)
python fb2_to_docx.py --pdf-pages 5-20 manual.pdf manual.docx   # only these pages of a PDF file
python fb2_to_docx.py --blue-links book.fb2        # contents links in blue and underlined
python fb2_to_docx.py --font "Times New Roman" book.fb2  # one font for all text (default: that of a Word, ODT, RTF or PDF file, otherwise Calibri, headings Cambria)
python fb2_to_docx.py --font-size 13 book.fb2      # body text size in points; headings grow in proportion (default: that of a Word, ODT, RTF or PDF file, otherwise 11)
python fb2_to_docx.py --margins 2.5 book.fb2       # page margins in cm (default: those of the document, or 2)
python fb2_to_docx.py --paper a5 book.fb2          # a4 (default), a5, b5 or letter
python fb2_to_docx.py --no-document-page a.odt a.docx  # A4 paper and 2 cm margins, not those of the document
python fb2_to_docx.py --info-page book.fb2         # a page with the annotation, series, translator and publisher
python fb2_to_docx.py --cover-thumbnail book.fb2   # the cover as the file's picture in Windows Explorer (DOCX only)
python fb2_to_docx.py --epub-maker libreoffice book.fb2 book.epub  # make the EPUB with LibreOffice
python fb2_to_docx.py --epub-maker builtin --font Georgia --epub-spacing 1.5 book.fb2 book.epub  # own EPUB with a font and line spacing (also in Settings)
python fb2_to_docx.py --rtf-maker libreoffice book.fb2 book.rtf    # make the RTF with LibreOffice
python fb2_to_docx.py --pdf-maker libreoffice book.fb2 book.pdf    # make the PDF with LibreOffice
python fb2_to_docx.py --encoding windows-1251 book.fb2 book.txt  # text encoding (default utf-8)
python fb2_to_docx.py --input-encoding koi8-r old.txt   # read a text file in KOI8-R, when its letters come out wrong
python fb2_to_docx.py --chapter-lines "Day 1; Epilogue" diary.txt   # chapters begin with lines such as "Day 1", "Day 2"
python fb2_to_docx.py --paragraphs indent old.txt   # an indent begins a paragraph (or: line, empty-line)
python fb2_to_docx.py --language fr book.epub book.docx   # the book is in French, whatever the file says
python fb2_to_docx.py --replace "Downloaded from example.com" "" book.fb2 book.epub   # delete a text everywhere
python fb2_to_docx.py --pdf-password secret book.pdf      # open a protected PDF; without it the program asks
python fb2_to_docx.py --deleted-text draft.docx    # keep text deleted with Track Changes, struck out
python fb2_to_docx.py --text-look page.html page.docx   # keep the colours, fonts and text sizes of web pages and e-books too
python fb2_to_docx.py --no-text-look letter.docx letter.pdf   # leave out colours, fonts and text sizes
python fb2_to_docx.py --all-spaces notes.txt notes.docx   # keep several spaces in a row and at the start of a paragraph
python fb2_to_docx.py --punctuation-spaces all notes.txt notes.docx   # "Hello , world !" becomes "Hello, world!"
python fb2_to_docx.py --dashes story.txt story.epub   # "word - word" becomes "word — word"
python fb2_to_docx.py --reduce-pictures 1700 album.epub album.docx   # very large pictures: longer side 1700 pixels (300 to 10000)
python fb2_to_docx.py --comic-pages comic.cbz comic.pdf   # comic book: each page the size of its picture, no margins
```

`--reduce-pictures` (in Settings, **Reduce very large pictures** on the **Advanced** tab) makes books with large photos or scans much smaller. The number is the longer side of a picture in pixels. Settings suggests three sizes, and you can type any number from 300 to 10000 there. A size of 2500 is enough for large tablets and for printing on A4 paper, 1700 for e-readers, 1200 for phones. Smaller pictures stay exactly as they are, and so does a picture that would not take clearly less space. Long strips, as in web comics, keep a width of at least half that number, so that they can still be read. Pictures keep their size on the page, their transparent parts and their colour profile; JPEG pictures stay JPEG, and of the others, photos become JPEG of high quality and drawings PNG. Fine details that show only when a picture is enlarged are lost, so keep the original file. TXT files have no pictures, so nothing changes there.

`--comic-pages` (in Settings, **Comics (CBZ) as PDF: pages the size of the pictures, without margins** on the **Advanced** tab) makes a PDF file that holds only the pictures of a `.cbz` file, each filling its own page, including the first one, which is the cover. The title and the authors are in the properties of the file. A page gets the size of the scanned page if the picture states a resolution of more than 96 dots per inch and the size is that of a book or magazine page. Otherwise it is 26 cm high, like a printed comic book, or as high as the scanned pages of the same book. A double page that is one picture becomes one page, twice as wide; it is not cut in two. A long strip of a web comic becomes one long page. Such files are always made by Konvertum itself, even if LibreOffice is chosen for PDF files.

`--page-breaks 2` starts chapters and their level-2 headings on new pages, and so on.

The information page comes after the cover and before the title. Its labels (Series, Translated by, Published by) are in the book's language for Russian books and books in closely related languages, and in English otherwise. The annotation also becomes the document's comments, and the series its subject, which Windows Explorer shows in the file's details.

`--epub-maker` chooses the program that makes EPUB files: `builtin`, Konvertum itself (the default), or `libreoffice`. Konvertum writes a standard EPUB 3 e-book: one file part per chapter, the book's own table of contents for the reader's menu, notes as pop-up notes (on readers that support them) with a link back, clickable web links, joined table cells, the cover (shown in the reader's library and as the cover page), the book's series, translator, annotation, publisher, genres, date and ISBN in the e-book's details, and the font if one is chosen. `--epub-spacing` sets the line spacing: `standard` (the default, as before), `1.5`, `double`, or `reader`, which leaves it to the e-book reader; in the interface: Settings, **EPUB line spacing**. Page size, margins, page breaks and font size are left to the e-book reader.

`--pdf-maker` chooses the program that makes PDF files: `builtin`, Konvertum itself (the default), or `libreoffice`. The pages made by Konvertum look like the Word document: the same paper size, margins, fonts, font size, headings, page breaks, cover, title and information page. Notes become footnotes at the bottom of the page where they are referenced, numbered 1, 2, 3, with links both ways. The table of contents has page numbers and clickable entries, the chapters appear in the PDF reader's bookmarks, and web links are clickable. The headers and footers of a document stand in the margins, also when the first, odd and even pages have different ones; the program adds page numbers of its own only to e-books, web pages and text files, not to Word, ODT and RTF files. Each part of a document keeps its own headers, footers and page numbers: they can be Roman or begin again at 1, and the table of contents shows them the same way. The fonts are taken from the computer and embedded in the file, so it looks the same everywhere: on Windows Word's Calibri and Cambria (or the font chosen in Settings); where those are missing, similar fonts that have all the book's letters, such as Carlito, Liberation or DejaVu. Characters that these fonts do not have, such as Chinese characters or rare signs, are taken from other fonts of the computer. If the chosen font is not on the computer, or no font has some of the book's characters, the converter says so.

`--rtf-maker` chooses the program that makes RTF files: `builtin`, Konvertum itself (the default), or `libreoffice`. Konvertum writes the same document as the DOCX file in Rich Text Format, so Word, LibreOffice, WordPad and other word processors show the same paper size, margins, fonts, font size, headings, page breaks, cover, pictures, tables with joined cells, footnotes and clickable table of contents. The book's language is kept for spelling and hyphenation.

ODT (`.odt`, OpenDocument text) is the native format of LibreOffice Writer and OpenOffice; Word, Google Docs and most other word processors open it too. This program writes it itself, without LibreOffice, from the same document as the DOCX file, so it has the same paper size, margins, fonts, font size, headings (which LibreOffice's Navigator lists), page breaks, cover, pictures, tables with joined cells, footnotes at the bottom of the page and clickable table of contents. The table of contents is a real LibreOffice table of contents: **Tools > Update > Update All** adds page numbers. The book's title, authors and language are kept in the file's properties, and its language for spelling and hyphenation.

Plain text (`.txt`) holds the title and authors of an e-book, then the text, one line per paragraph, with blank lines around headings and between stanzas. Quotes are indented, table cells are separated by ` | `, and notes come at the end as `[1] text`, marked `[1]` in the text. `--encoding` chooses the encoding: `utf-8` (the default), `utf-8-bom` (UTF-8 with a signature that old Windows programs such as Notepad before 2019 need), `windows-1251`, `koi8-r` or `utf-16`. Lines end with Windows line breaks. Characters that the chosen encoding cannot hold become `?`, and the converter says how many different ones were replaced.

HTML (`.html`) makes the whole book one web page that any browser opens, with nothing else needed: the cover, the title, a table of contents with clickable entries, the chapters, pictures, tables with joined cells, verse and quotes, and the notes at the end, numbered, with links there and back. The pictures are stored inside the page, so the single file can be copied or sent on its own. The settings for the table of contents, pictures, cover and title page, information page, font and font size apply; blue contents links make the contents blue and underlined (otherwise they look like plain text), and the page-break choice applies when the page is printed. The text is shown in a column of comfortable width.

Markdown (`.md`) is plain text with simple marks that many programs show formatted, such as GitHub, Obsidian, Typora, VS Code and Pandoc: `#` for headings, `**bold**`, `*italic*`, `>` for quotes and epigraphs, `-` and `1.` for lists, and a table of contents whose entries link to the chapters. Links inside the book lead to the place they name, which gets an anchor (`<a id="…"></a>`) just before it. Notes become Markdown footnotes (`[^1]` in the text, `[^1]: text` at the end), which those programs show as real footnotes. Tables become Markdown tables when their first row is a header row; a table with joined cells or without a header row is written as a small HTML table, which Markdown allows, with bold, italic and links inside it written in HTML. The pictures are written as separate files into a folder next to the `.md` file, named like it with `_files` added (for `book.md`, the folder `book_files`), and the text links to them; keep the folder with the file. When a book is converted again, pictures of the same name in that folder are replaced, and other files in it are left alone. A book without pictures gets no folder. The text is UTF-8 with Windows line breaks.

#### Word to FB2

A Word file (`.docx`, `.docm` with macros, or a template, `.dotx` or `.dotm`) is converted the other way, to an FB2 book named like the Word file, unless another format is chosen (on the command line, give an output name such as `story.pdf`, or `-f pdf`). For those formats the Word file is first read into an FB2 book, which is then converted with all the settings. For FB2 itself the settings do not apply.

- Headings (Word's Heading 1, Heading 2 and so on) become the book's chapters and sections, nested by level. Text before the first heading becomes an untitled first section.
- Bold, italic, struck-out, raised and lowered text, monospaced text, web links and links inside the document are kept. Cross-references, also in old Word, ODT and RTF files, stay links to the place they name.
- Horizontal lines between paragraphs are kept, also from old Word, ODT and RTF files. FB2, Kindle, TXT and Markdown files get an empty line instead. Lines in tables and notes, frames around paragraphs and lines at headings are kept too, with their colour and thickness.
- Word footnotes and endnotes become FB2 notes, numbered [1], [2] and so on.
- Pictures are kept; GIF, BMP, TIFF and WebP pictures are turned into PNG or, if they are photos, into JPEG. EMF and WMF pictures, charts, SmartArt and drawn shapes become PNG pictures, also from old Word, ODT and RTF files. WordArt made in Word 2007 or earlier, or in LibreOffice, is drawn as a picture in DOCX, ODT, RTF and PDF files. Newer WordArt, and all WordArt in the other formats, becomes ordinary text. A picture at the start of the document stays there; in FB2, EPUB, KEPUB and AZW3 files it becomes the cover. In EPUB, Kobo, DOCX, ODT, RTF, PDF and HTML files the text flows round a picture that stands beside it, also from old EPUB, Word, ODT, RTF and HTML files. In the other formats such a picture comes after its paragraph; so does, in every format, a picture that takes up most of the width of the text or stands behind or in front of the text.
- Lists of figures and tables are kept, also from old Word, ODT and RTF files, but without page numbers. Their lines become links to the figures and tables when the file has such links. Word's own table of contents is left out, because the result gets a new one.
- The lines of an index lead to the places they name, also from old Word, ODT and RTF files, if the file still marks these places. Otherwise the index keeps its page numbers.
- Form fields of Word files keep what was chosen in them: tick boxes appear as ☒ and ☐, and a drop-down list as the chosen item.
- Tables are kept, with joined cells. Quotes (Word's Quote style) become quotes, or epigraphs when they come right after a heading; a right-aligned line in a quote becomes its author. Text boxes are placed after the paragraph that holds them. A file put whole into a Word file (Word, RTF, web page or text) is read at its place; if it cannot be read, the converter says so.
- In FB2, TXT and Markdown files, lists keep their bullets and numbers as text. In the other formats they stay lists.
- Formulas made in Word stay formulas in EPUB, DOCX, ODT, RTF, PDF and HTML files. So do those made with the old Equation Editor or MathType. In the other formats, and in a PDF when a formula cannot be drawn, they are written in one line of text: a fraction as a/b, a root as √(x), sums and integrals with their limits, the rows of a matrix separated by `;`. Powers and indexes stay raised and lowered. The converter says how many formulas to compare with the original. Formulas in ODT and RTF files, web pages and EPUB books (MathML) are treated in the same way.
- Text deleted with Track Changes is left out, also from old Word, ODT and RTF files. To keep it, struck out, tick **Keep text deleted with Track Changes** in Settings, on the **Advanced** tab, or use `--deleted-text`.
- Colours, fonts and text sizes are kept from Word (`.docx` and `.doc`), ODT and RTF files, and from PDF files that become DOCX, ODT or RTF files, and left out from other files. To keep them from all files, also web pages and e-books, or from none, use the list **Keep colours, fonts and text sizes** in Settings, on the **Advanced** tab, or `--text-look` (all files) and `--no-text-look` (none). A font or font size chosen on the **Main** tab is used instead of that of the file; larger and smaller text stays larger and smaller. In e-books made from Word, ODT and RTF files, the font of the ordinary text is left to the e-reader.
- Several spaces in a row inside a paragraph become one space, also where they stand around bold or italic words; spaces at the start and end of a paragraph go. Non-breaking spaces, program code and the indent at the start of a line of verse stay as they are. In Word (`.docx` and `.doc`), ODT and RTF files, text in a typewriter font, such as Courier or Consolas, is read as program code. If nearly all the text of the file is in such a font, as in many manuscripts, it is read as ordinary text. To keep several spaces in a row and the spaces at the start of a paragraph everywhere, tick **Keep all spaces** in Settings, on the **Advanced** tab, or use `--all-spaces`. This works for TXT, Markdown, Word, ODT, RTF, FB2 and FB3 files. In TXT files, a paragraph set in with spaces then stays an ordinary paragraph with its spaces and does not become a quotation. The spaces at the start of a heading or a note and spaces at the end of a line are not kept. The setting has no effect on web pages, EPUB and Kindle books, where several spaces show as one (except where the style of the page keeps them), or on PDF files. If you also choose to remove the spaces before punctuation marks, those are removed. Spaces before punctuation marks, as in "Hello , world !", are kept by default. To remove them before , . ; : ! ? and also inside brackets and inside the quotation marks « », ‹ ›, “ ”, „ “ and ‘ ’, tick **Remove spaces before punctuation marks** in Settings, on the **Advanced** tab (or use `--punctuation-spaces all`; with `commas`, only the spaces before commas are removed). A space on the wrong side of the sign goes to the other side: "word ,word" becomes "word, word" (the signs . : ! ? only between letters that are not Latin, because names such as ".html" are written that way). In French text the space before ; : ! ? is not removed but becomes a non-breaking space, and so do the spaces inside quotation marks, so that no line starts with such a sign; where there is no space, none is added. This applies in a paragraph or book marked French, and in French passages found in a book in Cyrillic letters. Program code and web and mail addresses are never changed, and a sign that is not punctuation there keeps its space, as in " .NET", " ,5", " :)", "12 : 30" or " ...".
- Invisible zero-width spaces, which web pages often leave and which disturb searching, are removed; they stay between the letters of scripts written without spaces, such as Thai. The joiners that Arabic, Persian and Indian scripts need, and soft hyphens, stay. Joined letters such as "ﬁ" and "ﬂ", as old PDF files have them, become ordinary "fi" and "fl", so that searching finds the word.
- Hyphens used as dashes are left as they are by default. Tick **Replace hyphens used as dashes with dashes** in Settings, on the **Advanced** tab, or use `--dashes`, to make "word - word" and "word -- word" into "word — word", "word--word" into "word—word", and "- " at the start of a line of dialogue into "— ". German, French, Polish, Czech, the Scandinavian and some other languages get the shorter dash, "word – word". A book that already has dashes between words keeps to the one it uses more often, "–" or "—", so the two are not mixed; its own dashes are never changed. Hyphens between figures ("5 - 3", "1990 - 2000"), minus signs ("-5"), "--option", tables, program code and addresses stay. So do the items of a list that start with "- ": such lines count as dialogue only if they, or the lines next to them, have a question or exclamation mark or words of the narrator set off, as in "- Yes, - he said.", or if the rest of the book has such dialogue. When the converter cannot tell, the hyphen stays.
- Poems come back as poems, with their stanzas, titles and authors, and subtitles as subtitles, when their paragraphs have the styles this program gives them: **Verse**, **Verse Quote**, **Poem Title**, **Text Author** and **Section Subtitle**.
- The book's title, authors, language and annotation come from the Word file's details (**File > Info** in Word). If the details have no title, a Title-style paragraph at the start is used, and failing that the file name. Several authors are separated with `;` or `,`.
- A Word file made by this program from an FB2 book comes back without its table of contents, title page and book information page, and the series, translator and publisher go back into the book's details.

#### FB3 books

An FB3 book (`.fb3`, the newer format of the FictionBook family) is converted in the same way as an EPUB book: to an FB2 book named like the FB3 file, unless another format is chosen. Chapters, notes, poems, epigraphs, quotes, lists, tables, pictures, the cover and the book's details are kept. If the file holds only a sample of the book, the converter says so.

#### EPUB books

An EPUB e-book (`.epub`) is converted to an FB2 book named like the EPUB file, unless another format is chosen (on the command line, give an output name such as `novel.docx`, or `-f docx`). For those formats the book is first read into an FB2 book, which is then converted with all the settings, just like any FB2 book. For FB2 itself the settings do not apply.

- The page numbers of the printed book, if the book gives them, are kept in EPUB and Kobo files, so that an e-book reader can go to a page.
- The chapters come from the book's own headings, or, where a page has none, from the book's table of contents. The book's cover page, title page, table-of-contents page and notes pages are not repeated in the text.
- Footnotes and endnotes become FB2 notes, numbered [1], [2] and so on.
- Pictures are kept (GIF, BMP, TIFF, WebP and SVG are converted to PNG, photos to JPEG), and so are tables with joined cells, links, lists, bold, italic, crossed-out, superscript and subscript text. Verse marked as a poem becomes FB2 verse, and quotes become quotes; so do epigraphs, subtitles and signatures. The program knows them by the names that publishing tools give their styles, also with numbers or other spellings (such as `poem1`, `stihi`, `epigraph2`, `citation`, `subtitle1`), and lines of verse given one by one (class `v` and the like) come together as one poem.
- The title, authors, translators, language, annotation, keywords, series, publisher, year, ISBN and cover come from the book's details. The subtitle, editors, illustrators and rights are kept in the FB2 book too, and return when it becomes an EPUB again.
- An EPUB made by this program from an FB2 book comes back with the same chapters, notes, verse and book details.

#### Kobo books

A Kobo book made by this program is a `.kepub.epub` file (the **KEPUB** button in the interface). It is an EPUB book with the additions that Kobo e-readers expect: the Kobo opens it in its own reading program, which has pop-up notes and reading statistics. Connect the Kobo to the computer with a USB cable and tap **Connect** on its screen, copy the file to the `KOBOeReader` drive, then eject the drive and unplug the cable. Keep the whole ending `.kepub.epub`: with `.epub` alone the Kobo treats the file as an ordinary EPUB book. The line spacing and the margins are set on the Kobo itself. A Kobo book without copy protection is read in the same way as an EPUB book.

#### Kindle books

A Kindle e-book (`.mobi`, `.prc`, `.azw` or `.azw3`) is converted in the same way as an EPUB book: to an FB2 book named like the Kindle file, unless another format is chosen.

- Both kinds of Kindle book are read: the older Mobipocket kind (most `.mobi` and `.prc` files) and the newer KF8 kind (`.azw3` files, and most `.mobi` files made since 2012, which hold both kinds; the newer one is used). Plain-text Palm books in a `.prc` file are read too.
- The chapters come from the book's headings or, in older books that have none, from the big-letter chapter titles and the book's own table of contents.
- Notes, pictures, links inside the book, bold and italic text, the cover and the book's details (title, authors, language, annotation, publisher, keywords, date and ISBN) are kept.

A Kindle book made by this program is an `.azw3` file. Copy it with a USB cable to the `documents` folder of the Kindle. Send to Kindle does not accept this format: make an EPUB for it. Kindles that cannot read KF8 books (the first two and the Kindle DX) cannot open it. Formulas are written in one line of text.

#### ODT, RTF, text, web page and Markdown files

An ODT document (`.odt` or the flat `.fodt`), an RTF document (`.rtf`), a plain text file (`.txt`), a web page (`.html`, `.htm`) or a Markdown text (`.md`) is converted like an EPUB book: to an FB2 book named like the file, unless another format is chosen (any format except its own). A file of one of these kinds that is alone in a zip archive is read too.

- **Comic books:** a `.cbz` file (a zip archive of pictures) becomes a book of its pictures, in the order of their numbers (page 2 before page 10). The first picture is the cover. The title, series, authors and summary come from the `ComicInfo.xml` file inside, if there is one. In PDF files, the pages can have the size of the pictures instead of A4 paper with margins (see `--comic-pages` above).
- **ODT:** headings become chapters, footnotes and endnotes become FB2 notes, and bold, italic, struck-out, raised and lowered text, links, lists, quotes, tables with joined cells and pictures are kept. Poems and subtitles in this program's own styles (as in Word files) come back as poems and subtitles. The title, authors, language, description and keywords come from the document's properties (**File > Properties** in LibreOffice), or from its Title paragraph. The table of contents is left out, because the result gets a new one.
- **RTF:** headings (by their outline level or their style, such as "Heading 1" or "Заголовок 1") become chapters, footnotes and endnotes become FB2 notes, and bold, italic, underlined, struck-out, raised and lowered text, links, tables with joined cells and pictures are kept. Paragraphs set in from the left become quotes. The title and authors come from the document's properties or its Title paragraph. Poems and subtitles in this program's own styles (as in Word files) come back as poems and subtitles. Formulas are kept as those of Word files are. Hidden text and a table of contents made by the word processor are left out; the result gets a new table of contents.
- **PDF files:** reading is meant for books and articles. Most PDF files say only where each letter stands on the page, so paragraphs, headings and notes are determined from the appearance of the pages: words divided at line ends are joined, two columns are read one after the other, footnotes are linked to their marks. Headers, footers and page numbers become the headers, footers and page numbers of a DOCX, ODT or RTF file; the other formats leave them out. DOCX, ODT and RTF files keep the fonts, colours, paper size, columns and page starts of the PDF file, and its printed table of contents and lists of figures and tables with their page numbers. The other formats get a new table of contents, and lists of figures and tables without page numbers. Pages with many boxes, such as brochures, keep their text, but not their exact layout. Text inside diagrams stays part of the picture. If the file has bookmarks for its headings, they decide which lines are headings. Headings, paragraphs and tables that the file marks itself are used where they agree with the look of the page. Comments are kept in DOCX, ODT and RTF files. What was filled into a form or typed onto a page is read as text, and struck-through and underlined words stay so; highlighted words keep their colour if colours are kept in Settings. Files attached to a PDF file are left out; the converter says so. Links inside the file, for example to notes, figures or the list of literature, lead to the same places in the result. Please check the result. Pictures, formulas on lines of their own and drawings are kept as pictures; tables drawn with lines stay tables, and so do tables without lines when their columns are clear; others become text. Simple formulas inside a line of text are read as text, complicated ones are kept as small pictures in the line; compare them with the original. A file protected with a password is opened once you type the password, which is not saved. When a file is damaged and text may be missing, the converter says so. Scans (pages that are only pictures) and pages whose text is only drawn are kept as pictures; the converter warns that their text cannot be edited, searched or copied. A file that has only such pages cannot be saved as TXT.
- **Plain text:** the encoding is detected automatically (UTF-8, UTF-16 with or without a byte order mark, Windows-1251, KOI8-R, DOS 866, Western Windows-1252, Central European Windows-1250 or ISO 8859-2, and the usual encodings of Japanese, Chinese and Korean). If a short text leaves a doubt, or some characters cannot be read (they become `�`), the converter says so; the encoding can then be chosen in Settings, on the **Text files** tab, or with `--input-encoding`: the list has encodings for Cyrillic, Western and Central European, Baltic, Greek, Turkish, Hebrew, Arabic, Vietnamese, Japanese, Chinese and Korean texts. That choice also applies to Markdown files, web pages and FB2 books. Paragraphs are found whichever way the file writes them: one line per paragraph, paragraphs separated by empty lines, or lines broken at a fixed width with an indent at the start of each paragraph. Chapters are found from lines such as "Chapter 1", "Глава 1", "Часть первая", "Prologue" or a lone Roman number, and from short lines set apart by empty lines. If the paragraphs or chapters of a text file are not found correctly, you can set them by hand (see **Text files: setting paragraphs and chapters by hand** below). The first short lines give the title and the author. Notes written as `[1]` in the text, listed at the end (under "Notes" or "Примечания", or alone), become real notes. In Japanese texts, readings written as 漢字《かんじ》 become reading marks (see Limitations).
- **Web pages:** headings become chapters, and footnotes (links to notes at the end of the page) become FB2 notes. Pictures stored inside the page, and pictures in the page's own folder or below it (such as the `page_files` folder a browser saves next to a page), are kept; pictures on the internet are not downloaded, and the converter says how many were left out. Menus, scripts, forms, page headers and footers are left out; when the page marks its main article and this holds most of the text, only the article is read, and the converter says so if it left out several paragraphs of other text. The encoding is taken from the page or detected automatically. The title and authors come from the page's title heading, `<title>` and author line.
- **Markdown:** headings (`#`, `##`...) become chapters, `[^1]` footnotes become notes, and bold, italic, ~~struck-out~~ text, quotes, lists, tables, code, links and pictures (from the file's folder) are kept. Formulas between `$` or `$$` signs are read as formulas; prices such as $5 stay text. A title block at the start (`title:`, `author:`, `lang:` between `---` lines, as Pandoc and many editors write it) gives the book's details.
- The program reads its own ODT, RTF, TXT, HTML and Markdown files back with the same chapters, notes, title and authors (and pictures, except from TXT).

#### Many books at once

Give several books, or a folder (its subfolders are included). Each result is named by a pattern built from the book's own details:

```
python fb2_to_docx.py books/                                   # each result next to its book, same name
python fb2_to_docx.py books/ -o converted --names "{last} {first}\{title}"
python fb2_to_docx.py a.fb2 b.fb2.zip -f pdf -o converted
python fb2_to_docx.py documents/ --all-kinds -o converted   # PDF files too
```

In a folder, every kind of file this program reads is converted, except PDF files, which are converted if you add `--all-kinds`. The files become DOCX files, or the format chosen with `-f`. Those that are in this format already are left as they are, and the program says how many there are. Word's own temporary files (names starting with `~$`), this program's unfinished results and links to files outside the folder are skipped. Keep the results in another folder (`-o`), or the next run will convert them too.

The pattern fields are `{title}`, `{author}` (last and first name of the first author), `{first}`, `{middle}`, `{last}`, `{series}`, `{number}` (number in the series) and `{file}` (the input file's name, the default). A `\` or `/` makes a folder. Characters that are not allowed in file names become `_`. If two books get the same name, the second one gets " (2)". A document that does not name its author keeps the name of its file if the pattern uses the author. Existing results are replaced, unless you add `--skip-existing`. Books that cannot be converted are listed at the end; the others are converted anyway.

### Interface

```
python fb2_gui.py
```

Choose the input file and the output format (FB2, EPUB, KEPUB for Kobo, AZW3 for Kindle, DOCX, ODT, RTF, PDF, TXT, HTML or MD, which is Markdown). Then pick where to save the result, or keep the suggested path, and click **Convert**. Besides FB2 books, you can choose an FB3 book (`.fb3`), an EPUB book (`.epub`), a Kindle book (`.mobi`, `.prc`, `.azw`, `.azw3`), a comic book (`.cbz`), a Word file (`.docx`, `.docm`, `.dotx`, `.dotm` or old `.doc`), an ODT file (`.odt`), an RTF file (`.rtf`), a PDF file (`.pdf`), a text file (`.txt`), a web page (`.html`, `.htm`) or a Markdown file (`.md`). For an e-book, the FB2 button is then chosen for you; for a document, such as a Word file or a web page, the chosen format stays if the file can become it. You can pick any other format instead, except the file's own. The line under the buttons says what the chosen file can become.

When one PDF file is chosen, the line **Pages** appears. Type there which pages to convert, for example `5-20`, `1, 3, 10-15` or `20-` (from page 20 to the end). Count them from the first page of the file, whatever numbers are printed on them. Links to pages that are left out become plain text, the table of contents lists only the headings of the chosen pages, and a note whose text is on another page keeps only its mark. The choice counts for this file only; when several files are converted, all their pages are taken.

To convert many books at once, choose several files with **Files…**, or a whole folder with **Folder…**, then choose the output folder. A folder is searched for every kind of file this program reads, except PDF files, which can be ticked in Settings. After you change the ticks, **Files…** also opens showing only the ticked kinds; its list of file types still has the other kinds and **All books and documents**. Files that are in the chosen format already, such as the results of an earlier conversion, are left as they are, and the program says how many there are. If there are 20 or more files to convert, the program says how many of each kind it found and asks whether to convert them. The **Advanced** tab in Settings has the choices for folders: which kinds of files to look for; whether to include subfolders (they are left out by default), and then whether to keep the folder structure in the output folder (otherwise all results go into one folder); and the largest number of files to convert at once: 1000 by default, at most 5000. If more are found, the search stops and nothing is converted. This number also counts for files chosen with **Files…**. If some results already exist, the program asks whether to replace them or keep them.

While a conversion runs, the **Convert** button becomes **Cancel**. Pressing it asks the conversion to stop, and it stops at its next page, paragraph or picture, usually within a fraction of a second; if one long step takes more than a few seconds, it is broken off. LibreOffice, while it is making a file, is stopped at once, together with the programs it started. A book that was being converted leaves no file behind, and a file of the same name that was to be replaced stays as it was. If a finished result is already replacing such a file, that is completed first, even if you close Konvertum. When many books are converted, the books finished before **Cancel** keep their results, and a message says how many files were left unprocessed. When the conversion ends, the button is **Convert** again.

If a file takes far longer than usual for its kind and size (at least 2 minutes, and up to 30 minutes for very large files), a message says so and asks whether to keep waiting or to stop this file. The program never stops a file by itself. When many files are converted, the others go on meanwhile, and the files you stopped are named at the end.

The **Settings** menu, next to **Help**, opens a window with three tabs. For some settings, a short hint appears when the mouse pointer rests on them.

- **Main** tab, the look of the result: how many heading levels the table of contents lists, which headings start on a new page, where the notes stand (as in the file, at the foot of the page or all together at the end), whether to leave out headers, footers and page numbers, or comments, whether to leave out pictures or the cover and title page, whether table-of-contents links are blue and underlined, and whether to add the information page. Under **Page and text**: the font, the font size, the margins, the paper size, whether both are taken from the document, and the line spacing of EPUB files made by Konvertum.
- **Main** tab, the names of the output files when many files are converted at once:
   – the same base name as the input file (the default): my_book.fb2 becomes my_book.docx;
   – a folder for each author, with the titles inside: Smith John\My book.docx;
   – "Author - Title": Smith John - My book.docx;
   – a folder for each series: My series\1 My book.docx;
   – **My own**: in a small window you put the name together from buttons (author, last name, first name, title, series, number in the series, original name, new folder) and any text between them, with an example below. A detail that a book does not have is left out, together with the signs around it.
- **Advanced** tab, input files: the language of the book, for files that state a wrong one (hyphenation, spell checking and dashes depend on it), your own replacements in the text (see below), and whether to keep text deleted with Track Changes, keep the colours, fonts and text sizes, keep all spaces, remove spaces before punctuation marks, and replace hyphens used as dashes with dashes.
- **Advanced** tab, folders and many files: the choices described above.
- **Advanced** tab, output files: whether a table of contents is added (automatically, always or never), which program makes EPUB, RTF and PDF files (**Konvertum** by default, or LibreOffice), the encoding of TXT files, whether to reduce very large pictures, whether to show the cover as the file thumbnail, and whether comics as PDF get pages the size of their pictures.
- **Text files** tab: the encoding of text files, with a preview, and what begins paragraphs, parts and chapters in TXT files (see below).

All settings are remembered for the next start, except the language of the book and the choices on the **Text files** tab, so that a choice made for one odd file does not apply to later ones. To have these remembered too, tick **Keep the settings** at the bottom of the Settings window. **Restore default settings**, at the bottom of the Settings window, restores all the defaults. The interface language and your list of replacements stay, but the replacements are turned off.

### Text files: setting paragraphs and chapters by hand

- **Preview…** shows the first lines of the chosen text, FB2, HTML or Markdown file as they read in the chosen encoding. You can try other encodings there until the letters are right. It also shows how the file marks its paragraphs. A file that starts with a byte order mark (BOM) is always read by that mark.
- **A new paragraph begins with** has four choices: automatic, each line, after an empty line, or with an indent (`--paragraphs`). With an indent, an empty line begins a paragraph too, unless the file has an empty line after nearly every line.
- **Lines that begin a part** and **Lines that begin a chapter** take the beginnings of such lines, separated by semicolons, for example `Day 1; Epilogue` (`--part-lines`, `--chapter-lines`). A number stands for any number, also a Roman one, so `Day 1` finds "Day 2" and "Day 15. The storm". Signs such as `* * *` can be used too; if a short title follows them, it becomes the heading. Lines of more than 100 characters are never headings. If you fill in either box, only these lines become headings. If both are empty, the headings are found automatically.

### Your own replacements

Tick **Make my own replacements in the text** in Settings, on the **Advanced** tab, and type in each line what to find and what to write instead. An empty right box deletes the text, for example a website's advertising line that is repeated in every chapter; a paragraph or heading with nothing left in it is deleted too. The replacements are made in the order of the list, in all kinds of input files: in the text, headings, notes, tables, comments, headers and footers, and the title of the book. Formulas, note numbers and pictures are not changed. After the conversion, the program says how many replacements were made.

Capital and small letters are told apart, and parts of words are found too, unless you choose otherwise under the list. The texts to find can also be regular expressions, written as in Python; `\1` in the new text stands for the first group. On the command line, use `--replace FIND NEW` (several times if needed), `--replace-ignore-case`, `--replace-whole-words` and `--replace-patterns`.

Under **Interface**, at the bottom of the **Main** tab, Settings also has **Output formats shown**: untick the formats you never use, and their buttons are hidden in the main window (all are shown by default; at least two must stay ticked). It also has **Language**: English (the default) or Russian. The interface changes at once, and the program remembers the choice for the next start, in `%APPDATA%\Konvertum\settings.json` on Windows or `~/.config/Konvertum/settings.json` on Linux. Settings saved by the program under its old name, FB2 Converter (in the `FB2Converter` folder), are taken over automatically the first time; the old folder is left as it is. The other settings are kept in the same file, and so are the format and the folders of the last successful conversion: at the next start that format is already chosen, **Files…** and **Folder…** open in the folder of the last books, and **Save as…** opens where the last result was saved. Until the first successful conversion, DOCX is chosen and the file windows open in their usual place. Nothing is written to that file until you change a setting or the language, or a conversion succeeds. In Russian, **Help > Readme** shows the Russian version of this Readme (`README.ru.md`). The book itself is not translated.

LibreOffice is looked for in its usual folders, then where Windows records its installation (so an installation in another folder is found too), then in the folders of the PATH. If LibreOffice is chosen in Settings for EPUB, RTF or PDF files but is not installed, Konvertum offers to make them itself instead, or else to open the LibreOffice download page.

If some pictures could not be shown, a message lists each one and says why, for example that it is missing from the book file. The text of the messages, of the Settings window and of the windows under **Help** can be selected with the mouse and copied, with a right click or Ctrl+C.

The **Help** menu has three items: **Readme** (this text), **Check for updates…** and **About**. The About window has two tabs: **Konvertum**, with the program version, its release date (on the command line: `fb2_to_docx.py --version`), a short description and the GitHub address; and **ISM**, with the logo. **Check for updates…** asks GitHub for the number of the latest version and offers to open the download page when a newer one is out, or when GitHub cannot be reached. The program connects to the internet only for this check, using the `curl` program that comes with Windows 10 and later and with almost every Linux: over HTTPS only, with the certificate checked and no redirects followed, and it sends nothing about the computer or you. Nothing is downloaded or installed by the program. The Settings, Readme and About windows open over the middle of the main window. On a screen set to more than 100% in the Windows display settings (for example 125%), the interface is drawn sharp at that size rather than stretched. The window icon and the About logo are drawn by `make_icon.py` and `make_logo.py`, which need Pillow.

### Windows executable

To build a single-file `Konvertum.exe` that runs without Python, run this on Windows:

```
build_exe.bat
```

It installs PyInstaller and Pillow, draws the icon and the logo, and writes `dist\Konvertum.exe`. Parts of Python and of the libraries that the program never uses (test and debugging tools, code colouring, OpenSSL and a few others; the list is in the script) are left out, so the file is smaller and starts sooner. The executable is not code-signed, so Windows SmartScreen may warn on first start. EPUB, RTF and PDF files made by LibreOffice, if chosen in Settings, still need LibreOffice on the computer that runs it.

### Linux executable

To build a single-file `dist/Konvertum`, run this on Linux or WSL:

```
sh build_linux.sh
```

It needs the `python3-venv` and `python3-tk` packages, and it installs the build tools into `.venv`. It also writes `dist/Konvertum.desktop`. Copy that file to `~/.local/share/applications/` to add the program to the applications menu. The entry points at the `dist` folder, so rebuild if you move the project.

The program runs on Linux systems that are not older than the one it was built on. Build on the oldest system you want to support.

## What is converted

How the parts of an FB2 book become a Word (DOCX) document. ODT, RTF and PDF files made by the program look the same; EPUB, TXT, HTML and Markdown files follow the same plan as far as their format allows.

| FB2 element                | DOCX result                                              |
| -------------------------- | -------------------------------------------------------- |
| `book-title`, `author`     | Document properties; title page of an e-book             |
| `coverpage`                | Centered cover picture, then a page break                |
| `section` / `title`        | Headings, one level per nesting depth (max 9)            |
| (generated)                | Table of contents before the first chapter               |
| `poem` / `stanza` title    | Centered bold paragraph, "Poem Title" style              |
| `p`, `v`                   | Paragraphs; verse in "Verse" ("Verse Quote" in quotes)   |
| `strong`, `emphasis`       | Bold, italic                                             |
| `strikethrough`            | Strikethrough                                            |
| `sup`, `sub`               | Superscript, subscript                                   |
| `code`                     | Courier New font                                         |
| `subtitle`                 | Centered bold paragraph, "Section Subtitle" style        |
| `epigraph`, `cite`         | "Quote" paragraph style                                  |
| `poem`, `stanza`           | Verse lines, with a blank line after each stanza         |
| `text-author`, `date`      | Right-aligned italic, "Text Author" ("Quote" in quotes)  |
| `empty-line`               | Empty paragraph                                          |
| `image` (block)            | Centered picture, scaled down to fit the page            |
| `image` (inline)           | Small picture, 0.25 inches high                          |
| `table` (`tr`, `th`, `td`) | "Table Grid" style; `th` cells bold; joined cells kept   |
| `a type="note"`            | Word footnote, or a raised mark if the note is missing   |
| Other bodies, e.g. `notes` | After a page break, unless they became footnotes         |

The table of contents is made for an e-book with at least three headings and for a document that had one itself, unless "Always" or "Never" is chosen in Settings. It lists three heading levels, or as many as chosen. `colspan` and `rowspan` join table cells. Notes that became footnotes are not repeated at the end. The others stand there under their own heading or, if they have none, under "Notes". The titles of poems and stanzas are not headings.

The file's declared encoding (for example UTF-8 or windows-1251) is respected.

The document uses the paper size and margins of the Word, ODT, RTF or PDF file it was made from, or A4 paper with 2 cm margins, unless chosen otherwise in Settings. Its language is taken from the book's `lang` field, so Word checks the spelling in the right language, and automatic hyphenation is on for e-books. Passages in another language, such as French passages in a bilingual book, are marked with their own language in EPUB, DOCX, ODT, RTF and HTML files, so they are hyphenated and checked in that language: where the book marks them (`xml:lang`), or else when their language is clear from their words (at least two words, eight letters, in the other alphabet with common words such as "et", "que", "the" or "und" among them: French, English, German, Italian or Spanish in a book in Cyrillic letters; Russian or a closely related language in other books). Names and single words are left as they are.

Body paragraphs (`p`), including those in quotes and notes, are justified. Headings, verse lines and table cells are not.

The styles for verse, poem titles, authors and subtitles look like ordinary text (verse in quotes like a quote). They are there so that the program knows these parts again when the file is converted back.

## Limitations

### Limits of the file formats

These come from the formats themselves, not from Konvertum.

- A table in Word can have at most 63 columns. Konvertum keeps to this limit in DOCX, ODT, RTF and PDF files: the cells of a wider row are put together, in order, in its last cell. EPUB, HTML and Markdown files keep every column.
- FB2 has no tables inside tables: in FB2, TXT and Markdown files, a table inside a table cell becomes the text of that cell, in order, without its rows and columns.
- RTF files made by this program itself are larger than DOCX files with the same pictures, because RTF stores pictures as text. The cover picture for Windows Explorer is for DOCX files only.
- TXT files have no pictures, and bold or italic text becomes plain text.
- HTML and Markdown files have no pages, so the paper size and margins do not apply. In Markdown, a link to a place the file cannot mark (such as one line of a heading) becomes plain text, a link whose address has spaces keeps only its words, the font settings do not apply, and raised, lowered and monospaced text is written with small HTML marks (`<sup>`, `<sub>`, `<code>`), which most Markdown programs show correctly. Lines of program code that are set in with spaces are written as a code block (between two lines of ```` ``` ````). Table of contents links in Markdown use the heading anchors of GitHub, VS Code and Pandoc; some programs, such as Obsidian, do not follow them.
- Plain text has no marks for bold, italic, pictures or verse, so they cannot come back. Chapters are found by guessing: a heading written in an unusual way may stay a paragraph, and a short line set apart may become a heading. Notes are found only when written as `[1]`.

### Limits of Konvertum

- The small reading marks over Japanese and Chinese words (furigana, pinyin) stay over their words in EPUB, Kobo, Kindle, DOCX, ODT, PDF and HTML files. FB2, RTF, TXT and Markdown files, and files made with LibreOffice, have them in brackets after the word: 漢字（かんじ）. They are read from EPUB and Kindle books, Word, ODT and RTF files, web pages, and Japanese text files that write them as 漢字《かんじ》. When a PDF file is read, they become lines of their own.
- Web links are clickable in every format except TXT: links to web pages (`http:`, `https:`), file servers (`ftp:`), e-mail addresses (`mailto:`) and phone numbers (`tel:`), also inside footnotes. In DOCX, ODT and RTF files they are blue and underlined, as Word shows links. Links from one place of the book to another (such as "see chapter 2") are clickable and blue in these files too. (Note links become footnotes, also when the book does not mark them as note links but they lead to a note.)
- A `colspan` that reaches past the table's last column is cut back to it.
- PDF files made by this program itself: words are not hyphenated, and notes that are referenced inside a table or another note, hold a table, or are longer than about 40% of a page, go to a Notes section at the end instead of the page bottom, with links both ways. A picture inside a line of text is shown at the height of the line.
- For safety, the program refuses:
   – FB2 books that declare XML entities;
   – `.fb2` files, EPUB books and Word files larger than 512 MB when unpacked;
   – Kindle books whose text is larger than 256 MB when unpacked;
   – files packed as zip archives (EPUB, CBZ, DOCX, ODT and `.zip`) that list more than 100,000 files, or contain a file of more than 1 MB that unpacks to more than 200 times its packed size;
   – books with more than 1,000,000 elements (paragraphs, italics, notes and the like);
   – Markdown files nested thousands of levels deep, or with a paragraph of more than 60,000 marks such as `*` or `[`.

  Pictures over 80 million pixels are left out (the size of a JPEG picture is read from its header). Links to files on the computer or the network, or to programs (such as `file:` or `javascript:` links), are not carried into the results; the linked words stay as plain text.
- A result is first written into a new temporary folder (named `~konvertum-` and a few letters) inside the result's folder, which on Linux and macOS only you can open, and gets its real name only when it is complete; the temporary folder is then removed. A Markdown file's pictures that replace pictures of an earlier result are put back if anything goes wrong, so the earlier file and its pictures stay together. A pictures folder that is a link to another place is not used. If a conversion fails, no half-written file is left, and a file of the same name that was to be replaced stays as it was. When many books are converted, a result never takes the name of one of the books being converted. If such a temporary folder is left behind, for example after a power cut, the next conversion into that folder names it: it may hold an earlier version of a result, so the program never removes it itself.
- Pictures in formats Word cannot show, such as WebP, are converted: photos to JPEG of high quality, which takes much less space, drawings (SVG, EMF and WMF too) and pictures with transparent parts to PNG. JPEG and PNG pictures of a book go into the result as they are, unless you choose to reduce very large pictures. A cut-off picture is shown as far as it goes. Pictures that are missing from the book file or damaged beyond use are left out; the converter says which ones and why (in a message, or as warnings on the command line).
- The table of contents lists the chapters as clickable links, without page numbers. To add page numbers in Word, right-click the table and choose **Update Field**, or use **References > Update Table**, then save. EPUB files have no table of contents in the text, because e-book readers show their own. A TXT file has none either. In HTML and Markdown files the entries are links, without page numbers.
- Old Word `.doc` files: files made by Word 6 or Word 95, and files protected with a password, cannot be read; the converter says so.
- Inside a zip archive FB2, EPUB and Kindle books are read; other files, such as Word files or pictures, are skipped. An ODT, RTF, PDF, text, web page or Markdown file is read from a zip archive only when it is the one such file there and the archive holds no books. A zip archive inside a zip archive is not opened.
- PDF files are read by a second copy of the program, which may use at most 2 GB of memory, so that a damaged or harmful file cannot stop the program itself. Files with more than 5,000 pages, or more than 200,000 letters on one page, are refused.
- EPUB, RTF and PDF files made by LibreOffice (when chosen in Settings) are created from the DOCX output, so their layout follows LibreOffice's rendering.
- EPUB and Kobo files made by this program itself leave the page size, margins, page breaks and font size to the e-book reader. The information page is included.
- ODT files made by this program show the table of contents without page numbers until it is updated in LibreOffice (**Tools > Update > Update All**).
- Charts, SmartArt and drawn shapes become pictures: three-dimensional effects and some fills are simplified, and shadows are left out. Macros (small programs inside a Word file) are left out and never run, also in old `.doc` files.
- ODT: the text of a text box or of a single drawn shape stays in its paragraph, and a text box with lists or tables follows it.
- EPUB books: copy-protected (DRM) books, such as many bought in online shops, cannot be read, and the converter says so. Page layout is not kept. A picture in the background of a page is kept only if the page has no other content. EPUB books made by LibreOffice do not mark verse and epigraphs, so these become ordinary text. Sound and video are left out; the converter says so. Text that the book itself hides is left out, unless a link leads to it or some readers may show it.
- Kindle books: copy-protected (DRM) books, such as most bought in the Kindle shop, cannot be read, and the converter says so; nor can the old Topaz books. Page layout is not kept. In older Mobipocket books, a note that has several paragraphs keeps only its first one as the note, and the rest stays in the text.
- Web pages: pictures on the internet are not downloaded, and pictures outside the page's own folder are not read; scripts and anything a page only shows when it runs in a browser are not kept, nor is the page layout. A page with several articles is read whole. Tags nested more than 100 levels deep (as in careless pages that open a tag on every line and never close it) are taken away, their text kept.
- Markdown: only the usual Markdown is read, with footnotes, tables, fenced code, `~~struck-out~~` text, formulas between `$` signs and Pandoc's `H~2~O` and `x^2^`; other extensions are read as plain text. A formula with a TeX command that the converter does not know stays as it is typed.
- RTF: formulas that a file keeps only as pictures are not read as formulas. Programs that cannot show formulas in RTF files show them as one line of text. The text and pictures of text boxes come after the paragraph they belong to.
- For a file that is not an FB2 book, the genre is chosen by the keywords or subjects named in the file. If they do not tell the genre, and always for Word files (`.docx`, `.docm`, `.dotx`, `.dotm`), it is set to "unrecognised"; change it in an FB2 editor if you like.
- Books with structural errors, such as a tag that is never closed, cannot be converted. Smaller faults are repaired: a wrong or missing encoding line, a stray `&`, web-page character codes such as `&nbsp;`, and invisible control characters. The converter says what it repaired.

## Tests

```
pip install pytest
python -m pytest
```

## License

This project is released under the [MIT License](LICENSE).

The ready-made programs hold PDFium and pypdfium2, under the BSD 3-Clause and Apache 2.0 licenses; their texts are at [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) and inside the program.

The license covers this tool's source code only. It grants no rights to the books you convert. Make sure you have the right to convert and share any book you process.
