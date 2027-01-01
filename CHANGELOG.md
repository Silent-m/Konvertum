# Changelog

All notable changes to this project are documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project uses [Semantic Versioning](https://semver.org/).

## [1.1.1] - 2027-01-01

### Fixed
- PDF files: fonts, text sizes, colours, paper size, margins, columns and page starts are kept in DOCX, ODT and RTF files.
- PDF files: in DOCX, ODT and RTF files, pictures stand where they are on the page, also beside text, and the printed table of contents stays with its page numbers.
- PDF files: tables keep the colours, lines and alignment of their cells; frames and coloured boxes round headers, footers and paragraphs are kept too (DOCX, ODT and RTF files).
- PDF files: lines between paragraphs, frames round several paragraphs, and the coloured backgrounds of words, titles and whole pages are kept in DOCX, ODT and RTF files.
- PDF files: on pages that change between one and two columns, each column begins with the same text as on the page.
- PDF files: words that stand under each other, such as opening hours, stay under each other, and several spaces in a row are kept.
- PDF files: bar codes are kept whole.
- PDF files: in account statements and bills, each entry has its own row, and amounts stay in their own columns, such as debit and credit.
- PDF files: the sender and the address of a letter stand side by side, as on the page.
- PDF files: forms and slides with a coloured background stay text.
- PDF files: photographs and drawings on scanned pages with recognised text are kept.
- PDF files: formulas inside a line have the size they have on the page.
- PDF files: more footnotes are linked to their marks.
- PDF files: words in slanted letters stay whole, and spaces and accents are read correctly in more files.
- PDF files: page numbers such as "Page 5 of 100" stay right when only some pages are converted, or when the first pages are not counted.
- PDF files: program listings on a coloured ground stay text, each line on its own line, instead of pictures.
- PDF files: headers that name the chapter and the section become headers of the document, and no longer stand between the paragraphs.
- Word, ODT and RTF files with large pale words across the page, such as DRAFT, or with WordArt from Word 2007 or earlier can be converted to DOCX, ODT, RTF and PDF files.

## [1.1.0] - 2027-01-01

### New
- Scanned PDF files are converted: each page is kept as a picture on a page of its own, and a warning says that the result has no text.
- PDF files: headers, footers and page numbers become those of the DOCX, ODT or RTF file.
- PDF files: printed lists of figures and tables are kept.
- PDF files: some of the pages can be converted instead of all, for example 5-20. The choice appears in the main window when one PDF file is chosen.
- Settings, **Main** tab: headers, footers and page numbers can be left out, and so can comments.
- Settings, **Main** tab: notes can stand at the foot of the page or all together at the end.
- Settings, **Advanced** tab: a table of contents can be added always or never, instead of automatically.

### Fixed
- A document gets a table of contents only if it had one itself; an e-book gets one as before.
- PDF files whose text is drawn as shapes, without letters: every page is kept whole, as a picture, with the same warning.
- PDF files: lines of text and chapter titles at the top or foot of a page are kept.
- PDF files: the headings follow the bookmarks of the file more closely.
- PDF files: drawn words at a chart, such as the names of its axes, stay with the picture.
- PDF files with unusual characters in a link address are converted.
- PDF files: tables with lines around their cells keep their rows, column widths and the lines inside a cell, also over many pages.
- PDF files: tables divided by lines with the names of their parts, and tables with a coloured head, stay one table.
- PDF files: forms, program listings and other text in frames or on a coloured ground stay text.
- PDF files: fewer paragraphs are cut in the middle, and each entry of a list stays a paragraph of its own.
- PDF files: diagrams made of boxes, mind maps, maps with their legends, charts in a frame and barcodes are kept as pictures.
- PDF files: names and values in short forms become a table.
- PDF files: a table that goes on in the next column of the page stays one table, and a heading on a coloured bar stands over both columns.
- PDF files: columns of tables are wide enough for their longest word where the page has room for it.
- PDF files: brochures with two pages on one sheet are read page by page and column by column.
- PDF files: pages kept as pictures take less space.
- EPUB books: text that the book hides is recognised in more cases, and text that another of its style sheets shows again is kept.
- FB2 can be chosen as the output format before a file is chosen.

## [1.0.0] - 2026-12-31

### New
- A file put whole into a Word document (Word, RTF, web page or text) is read at its place.
- Word templates (`.dotx`, `.dotm`, `.dot`) are read like Word documents.
- Markdown files: formulas between `$` or `$$` signs are read as formulas.

### Fixed
- PDF files: text turned sideways in the cells of a table is read.
- DOCX, ODT and RTF files made from documents: no new page begins after the table of contents. Books keep it.
- Files made by Konvertum and converted once more: the heading "Contents" of the old table of contents is no longer left in the text.
- EPUB books: text that the book itself hides is left out. Notes that open in a small window stay.
- EPUB books: an index of names or a list of figures made of links is no longer left out.
- Word files: words before and after a page or column break within a paragraph are no longer joined.
- Empty lines inside program code are kept, from Markdown, web pages, ODT, RTF and old Word files.
- Old Word files: rows of table headings, inner lists, letters struck out twice and note marks from fonts of signs are kept.

## [0.42.0] - 2026-12-30

### New
- Colours, fonts and text sizes of Word, ODT and RTF files are kept by default, also in headings, and so are the background colours of paragraphs. In Settings, on the **Advanced** tab, they can be kept from all files or from none.
- The paper size and margins of Word, ODT and RTF files are kept by default.
- A font, text size, paper size or margins chosen in Settings are used instead of those of the file.
- Documents, web pages and text files come out without added lines: their title and authors go into the details of the result. E-books get a title page as before.
- A table of contents is added from three headings on, or if the file had one. In Settings, **None** leaves it out.
- PDF files made from Word, ODT and RTF files have page numbers only if the document has them.
- DOCX and ODT files made from documents divide words at the ends of lines only if the document does. For e-books nothing changes.
- Files that are in the chosen format already are left as they are, and Konvertum says how many there are.
- **Remove spaces before punctuation marks** is one tick in Settings.
- On the command line, every kind of file in a folder is converted, except PDF files; `--all-kinds` adds them. Without `-f`, the results are DOCX files.

### Fixed
- Headings of documents keep their levels.
- Pictures in Word, ODT and RTF files stay at the left, in the middle or at the right, as in the document.
- Markdown files: lists of documents are real lists.
- Names of output files with author and title: a document that names no author keeps its own file name.
- DOCX, ODT and RTF files: the standard fonts are Calibri for the text and Cambria for the headings, as named in Settings.
- Documents with paragraphs in large letters are converted to PDF when their text sizes are kept.

## [0.41.1] - 2026-12-30

### New
- Settings, **Advanced** tab: **Keep all spaces** keeps several spaces in a row and the spaces at the start of a paragraph, in TXT, Markdown, Word, ODT, RTF, FB2 and FB3 files. It is off by default. (`--all-spaces` on the command line)

### Fixed
- Markdown files: a list inside a list is kept when it is indented by two or three spaces, and a list or table directly after a line of text is recognised.
- Markdown files: numbered lists keep their first number, and program code inside lists and quotes is kept.
- Program code keeps the spaces at the start of its lines in every format it is converted to.
- Word (`.docx` and `.doc`), ODT and RTF files: text in a typewriter font, such as Courier or Consolas, is read as program code and keeps its spaces, unless nearly the whole document is in such a font.
- Poems: lines set in with spaces stay set in, in every format.
- RTF files saved by LibreOffice: numbered headings stay headings and appear in the table of contents.
- Old Word files (`.doc`) with emoji: bold and italic text, tables and pictures after an emoji are read correctly.
- PDF files: joined letters such as "fi" and raised figures are read correctly on pages with Hebrew or Arabic words.
- Markdown files and web pages: a line in bold directly above a list or a table stays in the text; it is not taken for the author's name.
- When Konvertum is closed while it replaces an earlier file, the replacement is completed first.
- Word and RTF files: a damaged formula field with an extremely long number no longer stops the conversion.
- The setting **Replace hyphens used as dashes with dashes** no longer stops the conversion of FB2 books.

## [0.41.0] - 2026-12-29

### New
- FB3 books can be converted.
- LibreOffice files in the flat format (`.fodt`) and Word files saved as "Strict Open XML Document" can be converted.
- The lines of an index in Word, ODT and RTF files become links to the places they name.
- EPUB and Kobo files keep the page numbers of the printed book, if the book gives them.
- Konvertum asks before it is closed during a conversion and before the default settings are restored.

### Fixed
- Word and RTF files: a large first letter stays with its word.
- Word, ODT and RTF files: tick boxes and drop-down lists of old forms are kept, and so are automatic numbers, signs and formulas that Word makes with fields.
- When a note is referred to several times, every mark leads to the note.
- A message says so when sound or video of a book is left out.
- PDF files: a footnote stands on the page of its mark, and books with several long footnotes close together can be converted.
- PDF files: apostrophes, accented letters and other signs in formatted comments are read correctly.
- A message says so when a document has too many comments to keep them all.
- File and folder names that are typed or pasted are understood in more forms, and a message says what is wrong with a name that cannot be used.
- The mouse wheel no longer changes the choices in Settings.
- A message appears when an action fails unexpectedly.

## [0.40.0] - 2026-12-29

### New
- Headers and footers of Word, ODT and RTF files keep their tables, bold and italic text and, with **Keep the colours, fonts and text sizes of the input file**, colours, fonts and sizes.
- Text in columns stays in columns in PDF files and web pages too.
- Borders round the page, and lines and arrows that stand alone, are kept.
- WordArt made in Word 2007 or earlier, or in LibreOffice, keeps its shape in Word, ODT, RTF and PDF files, as do large pale words across the page such as DRAFT.
- Endnotes at the end of each section stay there, and each section keeps its own numbering. Note marks typed by hand, such as *, are kept.
- Tables inside notes stay tables, and PDF files keep the spacing between letters.
- EPUB files: a picture that is the background of a page without other content is kept.
- Reading PDF files: comments are kept in Word, ODT and RTF files, with their authors, dates and answers.
- Reading PDF files: text filled into a form or typed onto a page is read, and struck-through and underlined words stay so.

### Fixed
- Old Word `.doc` files: notes with a mark typed by hand and text boxes in headers and footers are read, and so are the descriptions of pictures.
- White text from dark boxes can be read when colours are kept.
- Documents with text only in their headers or footers can be converted.
- EPUB files with control characters in their pages can be converted.
- Documents with a very narrow table column can be converted to PDF.
- Reading PDF files: more tables are read correctly: tables without a line at the foot, tables with several lines in a cell, and tables that go on over several pages. The title and notes of a table printed sideways stay with it.
- Reading PDF files: two columns that stand very close to each other are read one after the other.
- Reading PDF files: captions inside the frame of a picture are read as text.
- Reading PDF files: hidden text of drawings is left out.
- Hebrew and Arabic PDF files: foreign names, numbers and brackets keep their order.

## [0.39.0] - 2026-12-29

### New
- Paper size and margins can be taken from the document: tick **Paper size and margins as in the document** in Settings (Word, ODT and RTF files).
- Pictures in headers and footers, such as logos, are kept in Word, ODT, RTF and PDF files.
- Endnotes stay endnotes in Word, ODT and RTF files, and stand at the end of the document in PDF files.
- Frames around paragraphs and lines between them keep their colour and thickness.

## [0.38.1] - 2026-12-28

### Fixed
- Drawings (SVG, EMF and WMF) that a document shows at several sizes are sharp at each of them. In web pages and Markdown files, drawings shown larger than their own size are sharp too.
- Files that show the same drawing many times, and web pages with many drawings and long style sheets, are converted faster.

## [0.38.0] - 2026-12-28

### New
- Word, ODT and RTF files keep more of their layout in DOCX, ODT, RTF and PDF files: tab stops with their dots, page breaks, the spacing of lines and paragraphs, alignment, landscape pages, and the column widths, row heights and lines of tables. Text in columns stays in columns, except in PDF files.
- SVG, EMF and WMF drawings are kept as pictures, in all kinds of input files.
- Charts, SmartArt and drawn shapes in Word, RTF and ODT files become pictures. The words in them are kept as the description of the picture, and TXT files show them. The text of WordArt is kept.
- EPUB and HTML files: text flows round pictures that stand beside it.
- RTF files: formulas are written as formulas, not as text.
- Formulas made with the old Equation Editor or MathType are read from Word and RTF files.
- Formulas drawn as pictures stand at the right height in their line.
- Settings: tick **Keep the settings** to keep the language of the book and the settings on the **Text files** tab too. It is off by default.

### Fixed
- Old Word `.doc` files: a table inside a table cell stays a table.
- Old Word files: Greek letters and other signs put in with Insert Symbol are kept.
- Capital letters set as formatting in Word, ODT and RTF files stay capitals.
- A document without a title no longer gets its file name as a heading.
- Pictures cut or turned in Word, RTF and ODT files are shown cut and turned.
- Pictures have the same size in PDF files as in DOCX, ODT and RTF files.
- RTF files: several pictures at one side of a paragraph stand one under another.
- Own replacements that would make the text far too long are stopped with a message, instead of using up the computer's memory.
- PDF files: a cover counts as a page when a document numbers its pages from 1 itself.

## [0.37.0] - 2026-12-28

### New
- Settings, new **Text files** tab: a preview shows how a text file reads in the chosen encoding before it is converted.
- **Text files** tab: you can set by hand what begins a paragraph in a TXT file (each line, an empty line or an indent) and which lines begin a part or a chapter, such as "Day 1" or "* * *".
- Settings, **Advanced** tab: your own replacements in the text of any input file, for example to delete a website's advertising line from every chapter. Regular expressions can be used too.
- Settings, **Advanced** tab: you can choose the language of the book when the file states a wrong one.
- The encoding of text files is now chosen on the **Text files** tab.
- Word, old Word, RTF and ODT files: each part of a document keeps its own page numbers in DOCX, ODT, RTF and PDF files, for example Roman numbers in the preface and 1, 2, 3 from the first chapter. The table of contents of a PDF file shows the same numbers.
- Word, old Word and RTF files: a part that has to begin on an odd or even page does so in DOCX, RTF and PDF files.

### Fixed
- Markdown files: code stays exactly as written, including a backslash at the end of a line.
- Word, old Word, RTF and ODT files: whether a picture stands beside the text is decided by the page size and margins of its own part of the document.
- Frames and lines in table cells look the same in PDF and Word files.

## [0.36.0] - 2026-12-28

### New
- Word, old Word, RTF and ODT files: the text flows round pictures that stand beside it, in DOCX, ODT, RTF, PDF, EPUB, Kobo and HTML files.
- Word, old Word, RTF and ODT files: each part of a document keeps its own headers and footers in DOCX, ODT, RTF and PDF files.
- Word, old Word, RTF and ODT files: lines in tables and notes, frames around paragraphs and lines at headings are kept in DOCX, ODT, RTF, PDF, EPUB, Kobo and HTML files.

### Fixed
- PDF files: a large picture in a line of text no longer covers words.
- Markdown files with many unclosed tags are read quickly.

## [0.35.0] - 2026-12-27

### New
- Settings, **Advanced** tab: very large pictures can be reduced, which makes files with large photos much smaller. Choose one of three sizes or type your own. It is off by default.
- Settings, **Advanced** tab: comics (CBZ) can become PDF files whose pages have the size of the pictures, without margins. It is off by default.
- Word, old Word, RTF and ODT files: horizontal lines between paragraphs are kept in DOCX, ODT, RTF, PDF, EPUB, Kobo and HTML files. The other formats get an empty line instead.
- RTF files: formulas made in Word are read, as in Word files.
- RTF files: poems and subtitles written by Konvertum come back as poems and subtitles.

### Fixed
- Cancel, "Stop this file" and closing Konvertum no longer damage an earlier result that is being replaced.
- If an earlier result cannot be put back, for example because the disk is full, its copy is kept in the folder that the message names.
- PDF files: photos that some cameras and photo programs save in an unusual way are no longer missing.
- Word, old Word, RTF and ODT files: cross-references, such as "see Figure 1", stay links.
- Lists of figures and tables made in LibreOffice and saved as DOCX, DOC or RTF keep their links and no longer show old page numbers.
- RTF files: text marked as hidden is left out, as in Word files.
- Word files (.docx): a message says when parts of the document have different headers or footers, because the result has only the first ones.
- Markdown files: links to a line of a poem, a table cell or a line of a title also work, and a heading may have a name of its own for links, as in `## Second part {#part2}`.

## [0.34.0] - 2026-12-27

### New
- PDF files: the comments of Word, ODT and RTF documents are kept as small yellow notes that open with a click.
- PDF files: the headers and footers of Word, ODT and RTF documents are kept, also when the first, odd and even pages have different ones.
- When a file takes far longer than usual to convert, a message asks whether to keep waiting or to stop it. When many files are converted, the others go on meanwhile.

### Fixed
- Books with WebP, BMP or TIFF photos give much smaller files: the photos are saved as JPEG of high quality. Drawings and pictures with transparent parts are saved without loss.
- PDF files with PNG pictures are smaller, with no loss of quality.
- A picture that a book holds several times under different names is stored only once in EPUB, Kobo, Kindle and PDF files.
- 16-bit grey PNG pictures are no longer white in PDF files.
- Cancel now also stops a conversion that is held up in one long step.
- Word files: links, lists of figures and tables, and the table of contents are also read correctly in files that store them in a shorter form, as some programs do.
- Japanese text files: when the same phrase comes several times, each word keeps its own reading mark.
- A zip archive that cannot be unpacked no longer stops the conversion of the other files of the folder.

## [0.33.0] - 2026-12-26

### New
- The small reading marks over Japanese and Chinese words (furigana, pinyin) are kept: over the words in Word, ODT, PDF, EPUB, Kobo, Kindle and HTML files, and in brackets after the word in FB2, RTF, TXT and Markdown files.
- Old Word files (.doc): pictures that stand beside the text are kept.
- Word, ODT and RTF files: lists of figures and tables are kept, without page numbers. Their lines are links to the figures and tables when the file has such links.
- If some text of a file could not be kept, the message after the conversion says so first, under "Some text is missing".
- After converting many files at once, the final message also shows the notes about single files, such as pictures that were left out.
- Settings: the choice "Files to look for" (Advanced tab) now also counts for the **Files…** button. If you change the ticks, its window opens showing only the ticked kinds; all other files can still be chosen there.
- Help: the text of the Readme and About windows can be selected and copied.
- With the choice "Remove before , . ; : ! ?", spaces inside quotation marks, as in "« word »" or "“ word ”", are removed. In French text they become non-breaking spaces instead, and so does the space before ; : ! ?, so that no line starts with such a sign.
- With the choices that remove spaces before commas or before all signs, "word ,word" becomes "word, word".

### Fixed
- Long web pages, EPUB and Kindle books and Markdown files whose paragraph marks are never closed, as in some online libraries, are read to the end, each paragraph on its own.
- Web pages, EPUB and Kindle books: text written in a table outside its cells, tables whose rows are not marked, and text after a reading mark that is not closed are kept.
- Web pages: the text after a menu that is not closed is kept.
- Web pages: when the marked article holds only a smaller part of the text, the whole page is kept. When several paragraphs around the article are left out, a note says so.
- Damaged EPUB pages: the text after a line break that is not closed is kept.
- EPUB books that lack some of their own pages: the converter now names these pages.
- Files that hold only a title and pictures, such as a comic saved as PDF, keep their pictures.
- Word, ODT and RTF files: a picture beside the text comes after its paragraph, not in the middle of a sentence, and does not cover the text in PDF files.
- Old Word files (.doc): links to other places in the document work.
- Old Word and RTF files: words with reading marks are kept.
- Ctrl+C, Ctrl+V, Ctrl+X and Ctrl+A work in text fields when the keyboard is set to Russian.
- Replacing hyphens with dashes: items of a list keep their hyphen in most cases, also when they are whole sentences.

## [0.32.0] - 2026-12-26

### New
- Settings: spaces before punctuation marks, as in "Hello , world !", can be removed, before commas only or before all of , . ; : ! ?. They are kept unless this is chosen. In French text the space before ; : ! ? stays. With the choice for all signs, spaces inside brackets, as in "( word )", go too.
- Settings: hyphens used as dashes, as in "word - word" or at the start of a line of dialogue, can become dashes. They are left as they are unless this is chosen.

### Fixed
- Reading books and documents: several spaces in a row inside a paragraph, also around bold or italic words, become one space. Non-breaking spaces, program code and the indent of verse lines stay.
- Reading books and documents: invisible zero-width spaces left by web pages are removed, and joined letters such as "ﬁ" become ordinary "fi", so that searching finds the words.
- PDF files in Hebrew or Arabic: an English sentence that holds a Hebrew or Arabic word is read in the right order.
- PDF files made from Arabic books: the titles "Contents" and "Notes" show all their letters.
- Quotation signs and vowel marks no longer count as letters when the program decides on which side a paragraph starts.
- PDF files in Hebrew or Arabic: paragraphs of one line, and English lines among them, are no longer joined.
- Making PDF files: two words no longer run together where a paragraph in Hebrew or Arabic, or one with formulas, goes on to the next page.

## [0.31.0] - 2026-12-26

### New
- Kobo books (KEPUB) can be made. Copy them to a Kobo with a USB cable.
- Books in Hebrew, Arabic, Persian and Urdu: the text starts at the right and runs from right to left in every format, and PDF files in these languages are read.
- Settings: 15 more encodings for text files, for Western and Central European, Baltic, Greek, Turkish, Vietnamese, Hebrew, Arabic, Japanese, Chinese and Korean texts.

### Fixed
- PDF files: two separate tables on consecutive pages stay two tables when the second has its own title or column headings, or when the first ends well above the foot of its page.
- Text files: the "Title:", "Author:" and "Language:" lines at the start go into the book's details and no longer appear in the text; several authors are kept as separate authors.
- Text files in Traditional Chinese are recognised also when they contain characters that Windows added to Big5.
- Kindle books (AZW3): genres are written as names, such as "Fantasy", not as codes.
- FB2 books with a three-letter language code, such as "rus", get the right language in Word and EPUB, and the table of contents gets its title in that language.
- PDF files: long tables without lines between the rows stay whole, and rows of figures are kept apart.
- PDF files: pages with five or uneven columns, and contents pages in two centred columns, are read in the right order.
- PDF files: poems in smaller letters, short stanzas and poems that fill a page keep their lines inside a prose book.
- Web pages: old reports typed page by page get their headings and whole paragraphs, without the page headers.
- Text files: a text that is set in from the edge as a whole is divided into paragraphs correctly.
- Text files in Japanese: the reading marks after a word, as in 吾輩《わがはい》, are left out.
- A zip archive with several text files or web pages gets a message that says what to do.

## [0.30.0] - 2026-12-26

### New
- Kindle books (AZW3) can be made. Copy them to a Kindle with a USB cable; for Send to Kindle, make an EPUB.
- A file named "Author - Title" gives the book its author and title when the file itself names none.
- Genres are kept: as names in EPUB books, and as FB2 genres when EPUB and Kindle books become FB2.
- French, German, Spanish, Italian and Polish books get "Contents", "Notes" and the book information page in their own language.

### Fixed
- PDF files: pages with three to five narrow columns are read in the right order.
- PDF files: a table that runs over several pages becomes one table; tables without lines and tables printed sideways are read.
- PDF files: notes at the end of a chapter or of the book become notes, and the numbers in the text lead to the list of literature.
- PDF files: a poem inside a prose book keeps its lines, words such as "anti-apoptotic" keep their hyphen at a line end, captions no longer cut a paragraph, and the same small picture at the top or foot of every page is left out.
- PDF files: Greek letters and signs of some journal fonts are read.
- EPUB books: long chapters are divided into smaller pages, so that older e-readers can show them.
- EPUB books: a note without a title of its own has a link back to the text, and the table of contents is valid when the first chapters stand one level lower than later ones.
- EPUB books, Kindle books and web pages: notes marked n9, k87 or [1], and notes of books whose parts number them again, become footnotes.
- EPUB books and web pages without headings get their chapters from the table of contents.
- Text files: chapters, acts and scenes in more languages, numbered headings, titles of several lines; repeated page headers are left out.
- Text files in Japanese, Korean, Chinese, Hungarian, Polish and Czech are read without choosing the encoding, and 14 more languages are recognised.
- Kindle books: drawings such as formulas keep their description, or a message says that they were left out.

## [0.29.0] - 2026-12-25

### New
- PDF files: links inside the file, for example from the table of contents to a chapter or from the text to a figure, work in the result.
- PDF files that mark their headings, paragraphs and tables themselves: these marks are used where they agree with the look of the page.

### Fixed
- PDF files: old-style figures, small capitals and accents printed apart from their letter are read, and so are letters that the file wrongly calls spaces.
- PDF files: spaces next to a slanted f or j are kept, and French compounds such as "quarante-cinq" keep their hyphen at the end of a line.
- PDF files: in a book of verse, every line stays a line of its own.
- Web pages: a book typed as one block of text gets its paragraphs and chapters, text outside paragraphs is kept, and pages with tags of their own keep their paragraphs, verse and headings.
- Web pages saved by Word: footnotes become notes. Links inside old web pages work.
- EPUB books: poems with every line in a block of its own keep their lines, and text before the contents page is kept.
- EPUB books: chapters with bare numbers in the table of contents are no longer repeated as notes.
- EPUB and web pages: notes marked with Roman numbers, such as (iv), become footnotes.
- EPUB and Kindle books: notes that begin with an arrow, such as [←12], keep their links.
- Text files: files with control characters are read instead of refused, and verse keeps its lines.
- ODT files: some files that were refused are read.
- Books and web pages that do not name their language are no longer marked as English when they are in another language.
- Old Word files (.doc): the text of text boxes inside a table follows the table.
- Russian window texts, messages and Readme corrected.

## [0.28.2] - 2026-12-24

### Fixed
- EPUB and Kindle books: footnote numbers lead to their notes again, also in books that keep each note in an unusual way. Page and figure numbers are no longer taken for footnotes.
- FB2 books: notes with unusual links work in EPUB files.
- Notes in chapter titles become footnotes in DOCX, ODT and RTF files, and the table of contents no longer shows their numbers.
- A word that leads to a note, instead of a number, stays in the text.
- Word files: text in the same block as the table of contents is kept.
- Word and ODT files: automatic numbers such as 1.2, (a) or "Chapter 1:" are kept, and numbered ODT headings become chapters.
- ODT files: alphabetical indexes and lists of sources are kept.
- Old Word files (.doc): the text of text boxes is read.
- Word, old Word and RTF files: ordinary paragraphs in a "contents" style are kept.
- EPUB books: lines next to the table of contents are kept.
- RTF files: some files that were refused are read, and fonts such as "Arial Cyr" give the right letters.
- Word files: some slightly faulty files are read instead of refused.
- Comic books with thousands of description files are read quickly.
- Pictures shown many times are unpacked only once. A book whose repeated pictures would fill the disk is refused with a message when the result is RTF or HTML.
- Very wide pictures inside a line of text fit the page.
- EPUB books: apostrophes, dashes and quotation marks written as codes are kept, and so are chapters with such signs in their titles.
- EPUB books: notes marked like {1} become footnotes.
- EPUB books: a book laid out inside one large table gets its chapters.
- EPUB books: text that the book's style sets in ordinary letters is no longer turned into italics.
- EPUB books: lists of illustrations are kept.

## [0.28.1] - 2026-12-24

### Fixed
- PDF files with slightly turned text or leaning pages are read.
- PDF pages with very many short lines or links are read quickly.
- Reading a PDF file has a second memory guard, and the copy of the program that reads it ends when Konvertum is gone.
- A message says so when a page has more drawn parts or links than are read, or when signs of formulas could not be told.
- PDF files with fonts without a name are read in more languages.
- The help text of `--pdf-password` says that other programs on the computer can see a password given there.

## [0.28.0] - 2026-12-24

### New
- PDF files: simple formulas inside a line of text are read as text, with raised and lowered signs; complicated ones are kept as small pictures in the line.
- PDF files: a table without lines stays a table when its columns are clear. Tables printed sideways and tables with coloured cells are read too.
- PDF files of old scientific articles that do not name their letters are read: the letters are told by their shape.

### Fixed
- PDF files: Greek letters printed slanted and joined letters such as "fl" and "fi" are kept.
- PDF files: a hyphen that belongs to the word ("long-term") stays when it stands at the end of a line.
- PDF files: in tables, cells of several lines, cells beside several rows and headings of two lines are kept together; words inside a drawing are not taken for a table.
- PDF files: blocks of text side by side, as in letters and tickets, are read one after the other, and a paragraph that goes on after a picture stays one paragraph.

## [0.27.0] - 2026-12-24

### New
- PDF files can be converted to FB2, EPUB, DOCX, ODT, RTF, TXT, HTML and Markdown. This is meant for books and articles. A PDF file does not hold chapters, paragraphs and footnotes, so they are worked out from the look of the pages: look the result through. Formulas inside a line of text may come out damaged, and scans (pages that are only pictures) cannot be read.
- A PDF file protected with a password is opened once you type the password, which is not saved. If a PDF file is damaged and text may be missing, a message says so.
- When a folder is searched, PDF files are left out unless you tick them in Settings, on the **Advanced** tab.

### Fixed
- FB2 books: text that stands outside the paragraphs is kept, and a message says so.
- Web pages: a page that stands inside a form is read, and text between the items of a list is kept.
- Web pages and EPUB: captions of tables are kept.
- Word files: table rows and cells inside content controls (fields to fill in) are kept, and so is Japanese text with reading signs above it (the signs themselves are left out).
- ODT files: text in drawn shapes, the bibliography and more kinds of fields are kept.
- RTF files: the last row of a table is kept when its end mark is missing.
- Markdown: subtitles inside poems are kept.
- Books with many tables and long documents are converted to PDF faster, and old Word files (`.doc`) are read faster.
- RTF files made to fill the memory are read with much less of it, or refused.

## [0.26.0] - 2026-12-23

### New
- Formulas in PDF files are drawn as formulas; numbers of equations that the source marks stand at the right margin. A formula that cannot be drawn is still written in one line of text, and a message says so.

### Fixed
- Pictures in footnotes are kept in Word, ODT, RTF and PDF files, and tables in footnotes in PDF files.
- Special signs put in with Word's **Insert > Symbol**, and letters in the fonts Symbol, Wingdings and Webdings, are kept.
- RTF files: text boxes and floating pictures are read.
- ODT files: lists and tables in text boxes are read.
- In Word files that Konvertum makes, formulas on their own lines are stored correctly.
- Old Word, RTF, web page and EPUB files made to freeze the program or fill the memory are read quickly or refused.

## [0.25.2] - 2026-12-23

### Fixed
- EPUB: lines of verse that stand directly in a poem block are kept, and italics and bold that the style sheet sets for a whole paragraph too.
- EPUB and Kindle: chapters that only the book's table of contents names become chapters, and headings inside other marks, such as the scenes of a play, stay headings. A heading is no longer taken for the title of a book with a very short title.
- Kindle: old `.prc` books that hold a web page are read with their headings, italics and pictures. Verse that is only set in from the margin no longer comes out in italics.
- Word files: italics, bold, strikethrough and raised or lowered letters that come from a style are kept.
- Old Word files (`.doc`): dividing lines no longer cause a message about pictures left out.
- For a kind of file that cannot be read, such as `.pdb`, the message says so.

## [0.25.1] - 2026-12-23

### Fixed
- Word files: a picture inside a text box appears once, all text boxes of a grouped drawing are kept, and web links keep the part after "#".
- RTF files: the text of a note inside another note is kept.
- Comics with hundreds of pages, books with thousands of web links or of chapters with the same name, plain text files without empty lines, and paragraphs with thousands of bold or italic pieces are converted faster.
- With **Include subfolders**, Windows links to other folders (junctions) are not followed, so no book is counted twice.
- If another program, such as an antivirus, removes the finished file, a message says so. If it holds the safety copy of the earlier file, the new result is still saved.
- Web pages, Kindle, EPUB and old Word files made to freeze the program or fill the memory are read quickly or refused.

## [0.25.0] - 2026-12-23

### New
- Formulas from Word, web pages, EPUB and ODT files stay real formulas in Word, ODT, EPUB and web page files. In PDF, RTF, FB2, text and Markdown files they are text in one line, as before.
- Underlining, centring, indents and lists are kept in Word, ODT, RTF, EPUB, web page and PDF files. Lists are real lists there, not text with bullets.
- Table cells keep their paragraphs, lists and the tables inside them. Pictures keep their size and their description (PDF files: the size only).
- Comments, headers and footers of Word, ODT and RTF files are kept when the result is one of these formats.
- Colours (also of table cells), fonts and text sizes can be kept: Settings, **Advanced** tab. By default they are left out.
- Folders: the **Advanced** tab in Settings has a tick box for each kind of file to look for (all are ticked at first), the largest number of files to convert at once (1000 at first, up to 5000), and a choice to include subfolders and to keep the folder structure in the output.
- **Folder…** now looks for every kind of file, not only FB2, and leaves out subfolders, unless you choose otherwise in Settings. Files that are in the chosen format already are left as they are.
- Before 20 or more files of a folder are converted, the program says how many were found and asks whether to convert them. **Cancel** also stops the search.
- The names of the output files can be put together from the author, the title, the series and other details of the book, when many files are converted at once: Settings, **File names**, **My own**.
- The text of messages and of the Settings window can be selected with the mouse and copied.

### Fixed
- Numbered lists in Word files that do not start at 1 keep their numbers.

## [0.24.0] - 2026-12-22

### New
- Formulas from Word, web pages, EPUB and ODT files are written as text in one line, for example a/b, √(x+1), and sums and integrals with their limits. A message says how many to compare with the original.
- Text deleted with Track Changes can be kept, struck out: Settings, **Advanced** tab. By default it is left out.
- PDF files show Chinese, Japanese and Korean characters and rare signs when a font on the computer has them.
- The subtitle, editors, illustrators and rights of an EPUB book are kept in FB2 and return in EPUB; so do its subjects.
- A message says how many comments were left out of Word, RTF and ODT files, and how many formulas were left out of RTF files.

### Fixed
- Text deleted with Track Changes no longer appears in the result of RTF and old Word (`.doc`) files.
- Kindle files made to fill the memory or to run without end are refused at once.

## [0.23.1] - 2026-12-22

### Added
- **Formats shown** in Settings (Main tab, Program window): the formats never used can be hidden from the main window. All are shown at first; at least two stay.
- A message when a Word file (`.docx`, `.docm` or old `.doc`) holds macros: they are never run, and are left out of the result. Word files with macros (`.docm`) are read.

### Changed
- The Linux program is named `Konvertum`, with a capital K, like the Windows one.
- ReportLab 5.1.3; the build tool PyInstaller has an exact version (6.22.3).
- The Linux program is built with Python 3.14.11.
- Labels modified.
- Readme updated.

### Fixed
- Kindle books made to fill the memory or take minutes (a packing dictionary whose phrases share the same bytes, endless numbers in an index, entries that overlap, very many book details) are read with little memory or refused at once.
- Old Word files whose list of table sectors repeats the same sector are refused at once with little memory.
- A Markdown pictures folder that is a Windows junction (a link to another folder) is recognised with every Python version.
- When the result is open in another program and is the same file as another one on the disk (a hard link), it is not written into, so the book itself can never be overwritten.
- Files made to freeze the window or fill the memory are read quickly or refused with a message: FB2 books and web pages with a broken first line or an unsuitable encoding, broken style sheets, Kindle books with tags that never end or parts that repeat the same text, Word, old Word, ODT and EPUB files with endless lists or repeated rows.
- An EPUB book, web page or comic with an unusual sign or a very large number where a plain number belongs is read; so are RTF files with an unknown code page and old Word files without a list of styles.
- Large tables with joined cells, Word files with very many quotations, paragraphs with very many links and folders with thousands of books of the same name are converted quickly.
- On Linux, "Check for updates" uses the system's own libraries.

## [0.22.0] - 2026-12-21

### Added
- Poems stay poems when a book goes to Word or ODT and back: lines of verse, stanzas, poem titles, authors' lines and subtitles get their own paragraph styles (Verse, Verse Quote, Poem Title, Text Author, Section Subtitle), which look as before.
- Tests that send real books to every format and back and compare chapters, notes, poems, tables, links and every word. The books are not part of the repository; without them these tests are skipped.

### Changed
- The window is sharp on screens set to more than 100% (for example 125%).
- `requirements.txt` names exact library versions (Pillow 13.0.0, lxml 6.2.1, python-docx 1.2.0, reportlab 4.5.1, Markdown 3.11.4). Running from the source code needs Python 3.11 or newer.
- When the result cannot be saved, the message says why in plain words: open in another program such as Word, disk full, path too long, access refused, or a cloud folder not available. In English and Russian.
- Book pictures are opened only as JPEG, PNG, GIF, BMP, WebP, TIFF or ICO.
- Readme updated.

### Fixed
- FB2 files saved by the program have no stray spaces inside formatted text.
- Word, ODT and RTF files keep the space next to a link at the start or end of a paragraph.
- RTF files with a quotation inside a footnote are read.
- EPUB: an author with several roles keeps the name; poems marked as poems become poems, and a poem with its own heading stays in the table of contents; page numbers of the printed book are left out of the text.
- EPUB books whose file names differ from their list in capital letters or use `\` are read.
- Reading back the program's own Markdown and web pages: a table of contents with short entries (I, II, III) is left out; in Markdown, the contents line of a chapter named like the book leads to the chapter.
- Reading back the program's own ODT, RTF and EPUB files with a cover: the authors' line under the title is recognised.
- Phone photos stored on their side with a note to turn them stand upright in every format.
- Pictures whose code lacks its closing `=` signs are shown.
- A font chosen for PDF files is used at once, without restarting the program.
- A `/` or `\` in a title or series makes no extra folders when files are named from the book's details.
- More Windows device names (such as CONIN$ and COM¹) are made safe as file names.
- Newer Kindle books (KFX) get a clear message that they cannot be read.

## [0.21.1] - 2026-12-20

### Changed
- The window language is chosen in one place only, on the **Main** tab of Settings.
- Updates are checked from one place only, **Help > Check for updates…**.
- Settings tabs open with no choice highlighted.
- Labels modified.
- Readme updated.

### Fixed
- Text, RTF, old Word and Markdown files with far too many paragraphs are refused as soon as the limit of 1,000,000 elements is reached, while they are read, so they no longer take minutes and gigabytes of memory first. An FB2 book made of very many short tags such as `<empty-line/>` is counted too.
- Web and EPUB pages with very many deeply nested tags side by side are read quickly (100,000 of them in well under a second).
- When the old result is a link to another file (a symbolic link) and Windows cannot replace it, the program says so and never writes into the file the link points to.
- A short text file whose few letters only happen to be valid UTF-8 is reported as a guess that may be wrong.
- PDF files are made for books whose notes point to other notes, or that have a note mark in a table.
- Markdown files with thousands of links in one paragraph are read quickly; Markdown files nested thousands of levels deep, or with one paragraph of more than 60,000 marks such as `*` or `[`, are refused at once with a clear message.
- A text file with a paragraph longer than 10 MB is read whole.
- Long RTF paragraphs are read quickly (a paragraph of 50,000 Russian words in about a second).
- An FB2 book with a code of a character that cannot be in a book, such as `&#0;`, is read: the code is taken out and the report says so.
- Two messages are shown in Russian too: a result that is a link, and a Markdown paragraph with too many marks.

## [0.21.0] - 2026-12-20

### Added
- Old Word documents (`.doc`, Word 97 to 2003) can be converted to every format: text, headings, bold, italic, underlined, struck-out, raised and lowered text, links, footnotes and endnotes, pictures in the text, tables with joined cells, list bullets and numbers, and the title and authors from the document's properties. They can be chosen in the **Files…** dialog and are found in folders when every kind of file is searched.
- **Help > Check for updates…** (also a button in the About window) asks GitHub for the number of the newest version and offers to open the download page when a newer one is out. The program goes on the internet only when this is clicked, using the `curl` program of Windows 10 and later or of Linux.

### Changed
- Books with many pictures need much less memory: a Kindle book about a third as much when it becomes FB2 (the EPUB made on the way is kept in a temporary file on disk, and each picture's bytes are let go once it is in the book), and every book less when it becomes DOCX, RTF or PDF (a PDF with many pictures needs less than half the memory and is made about three times faster). The results look the same as before.
- **Check for updates** uses only HTTPS with the certificate checked, follows no redirect, ignores curl's own settings files, takes at most 64 KB and 15 seconds, reads nothing from GitHub's answer but the version number, sends nothing about the computer or the user, and says in plain words why GitHub could not be asked.
- PDF files made by the program are smaller (a book full of pictures by about a fifth), because pictures and pages are stored as they are rather than as text. The pages look exactly the same.
- New program icon: a green page and a pink page with a two-headed arrow above them.
- The About window has two tabs: **Konvertum**, with the name, version and date, a short description, the GitHub address and the update check; and **ISM**, with the International Stupid Machines logo, now wearing a black trilby with a blue ribbon.

## [0.20.0] - 2026-12-19

### Added
- Settings has two tabs: **Main** and **Advanced**. **Advanced** holds the new choice of the encoding of the text files read, who makes RTF, PDF and EPUB files, the encoding of TXT files and the cover thumbnail for Windows Explorer.
- The encoding of text, Markdown, web page and FB2 files can be chosen (Settings, **Advanced**; `--input-encoding` on the command line) for a file whose letters come out wrong. **Automatic** is the default and is chosen again at each start; a file that starts with a byte order mark is always read by that mark.
- The report says how many characters of a text, Markdown, web page, RTF or Kindle file could not be read (they become `�`), and when the encoding of a short text file is a guess that may be wrong.
- FB2 can be chosen as the format for a folder when Settings looks for every kind of file: every file except the FB2 books becomes an FB2 book.
- The **Files…** dialog lists `.xhtml` web pages and `.markdown` files.

### Changed
- Labels modified.
- Cancel stops the conversion at its next page, paragraph or picture, and nowhere else, so that stopping is always clean. LibreOffice is stopped at once together with the programs it started, so Cancel no longer waits until LibreOffice has finished.
- Tables wider than 63 columns (Word's limit) keep their extra cells together in the last cell of the row in DOCX, ODT, RTF and PDF files.

### Fixed
- Cyrillic text files in UTF-16 without a byte order mark are read correctly.
- Web pages and EPUB pages with tags nested more than 256 levels deep keep all their text.
- Zip archives are measured by every end record that Python could read, so an archive cannot hide how many files it lists.

## [0.19.2] - 2026-12-19

### Added
- Passages in another language than the book's, such as French passages in a bilingual book, are marked with their own language in DOCX, ODT, RTF, EPUB and HTML files, so Word, LibreOffice and e-book readers hyphenate them and check their spelling in that language. The language is taken from the book's own marks (`xml:lang`), or else found from the words when it is clear; names and single words are left as they are.
- Markdown files: links inside the book (such as "see chapter 2") lead to the place they name.
- DOCX, ODT and RTF files with notes kept at the end (no footnotes): note links are clickable and lead to the note.
- LibreOffice is also found where Windows records its installation, so an installation outside the usual folders is found without changing the PATH.
- If a temporary "~konvertum-…" folder was left behind in a result folder (for example after a power cut), the next conversion into that folder says so. It may hold an earlier version of a result, so it is never removed by the program.
- EPUB books: poems, stanzas, lines of verse, epigraphs, quotes, subtitles and signatures are also recognised by other names that publishing tools give their styles, such as `poem1`, `stihi`, `epigraph2`, `citation` or `subtitle1`, and lines of verse given one by one become one poem.

### Changed
- Cancel asks the conversion to stop, and it stops at its next page, paragraph or picture. Only a conversion that has not stopped after two seconds, because it is inside one long step, is stopped from outside as before. LibreOffice is stopped at once.
- Labels modified, in English and in Russian.

### Fixed
- A zip archive whose file names say they are UTF-8 but are not is refused with a clear message instead of stopping the program with an error.

## [0.19.1] - 2026-12-19

### Fixed
- Links from one place of a book to another (such as "see chapter 2") are clickable in DOCX, ODT and RTF files, as they already were in PDF, EPUB and HTML files. They are blue and underlined, like web links.
- A link that leads to a note becomes a footnote in DOCX, ODT and RTF files also when the book does not mark it as a note link, as EPUB, HTML, Markdown and PDF files already showed it.
- Soft hyphens (invisible hyphenation hints, common in Russian books) are written into DOCX files as Word's own optional hyphens.
- An EPUB book made from a book that gives the same id to two places has every id only once on each page, as the EPUB rules require.
- An FB2 book that says it is in windows-1251 (or another one-byte encoding) but is really saved as UTF-8 is read as UTF-8, with a note, instead of becoming unreadable letters.
- An FB2 book that says it is in UTF-8 (or says nothing) but is really saved in a one-byte encoding is read in the one that fits its letters: windows-1251 for Russian, windows-1252 for French and other Western European languages. Before, accented letters such as "é" became Russian letters.
- FB2 books: text inside parts that FB2 does not have (such as `<div>`) is kept as ordinary text instead of being lost, and paragraphs inside a paragraph become paragraphs of their own instead of running together. A note says so. Other books are not changed.
- EPUB books: web character codes such as `&nbsp;`, `&mdash;` and `&laquo;` in a page are read as the characters they stand for, and a page written as an old web page (unclosed tags, its encoding named only in a `<meta>` tag) is read whole, in its own encoding.
- Zip archives made by Windows' own "Compressed (zipped) folder" on a Russian or a Western European (such as French) computer: the names of the books inside, with letters such as "Ё" or "À", are read correctly, so results get the right names. Archives whose names are UTF-8 without saying so are read correctly too.
- RTF files: characters outside the basic range, such as emoji, are kept instead of becoming "�".
- A Word file that names a picture missing from the file is converted without that picture, with a note, instead of being refused. A Word file saved as "Strict Open XML" always gets the plain message that says how to save it as an ordinary Word document.
- A Kindle book with one damaged part of its text is converted with the rest of the text and a note, instead of being refused.
- ODT files: a picture that is only linked to, outside the file, is named in a note that says so, instead of being called a picture in an unknown format.
- Every kind of zip-packed file (EPUB, DOCX, CBZ and zipped books, as ODT files already were) is checked for files inside that unpack to far more than their size: such a page or picture is left out with a note, and such a book is refused.
- A book with more than 1,000,000 elements (paragraphs, italics, notes and the like) is refused at once with a clear message. Before, a very small file with millions of empty paragraphs could take gigabytes of memory.
- Kindle books: the dictionary that some Kindle books use to pack their text is checked before it is used, and a book whose parts overlap is refused before it is copied, so a damaged book can no longer take a lot of memory.
- The settings file is written whole: a new file is written first and then takes the old one's place, so a crash or a power cut never leaves it half written.
- When many books are converted and the results are named after the book files (the usual setting), each book is read only once, which makes converting faster (a 100 MB EPUB book: 1.5 instead of 4.1 seconds).

### Changed
- Every result of an ordinary book is exactly the same as with 0.19.0, except that links inside the book are clickable in DOCX, ODT and RTF files (FB2 and ODT files name the new version number).

## [0.19.0] - 2026-12-19

### Added
- Web links in a book are clickable in DOCX, ODT and RTF files too, as they already were in PDF, EPUB, HTML and Markdown files, also inside footnotes. They are blue and underlined, as Word shows links. Every format makes the same kinds of link clickable: web pages (`http:`, `https:`), file servers (`ftp:`), e-mail addresses (`mailto:`) and phone numbers (`tel:`); other kinds stay plain text, as before.
- Every choice in Settings is remembered for the next start (table of contents levels, page breaks, leaving out pictures or the cover and title page, blue contents links, the information page, the cover thumbnail, font, font size, margins, paper size, who makes RTF, PDF and EPUB files, EPUB line spacing, TXT encoding, what Folder… looks for and how results are named), in the same settings file as the language and the last format. The first start, with nothing saved, is exactly as before. A new button **Back to the usual settings** at the bottom of the Settings window puts every setting back to how it is the first time.
- The About window shows the release date next to the version, for example "Version 0.19.0, 19 December 2026" (in Russian "Версия 0.19.0 от 19 декабря 2026 г."). On the command line, `fb2_to_docx.py --version` prints the version and the date. Every version in this changelog has its release date.

### Fixed
- A zip-packed file (DOCX, ODT, EPUB, CBZ or a `.zip` archive) that lists more than 100,000 files inside is refused at once with a clear message, before its list of files is read. Before, such a file could take gigabytes of memory and a long time before it was turned down.
- A JPEG picture whose header states more than 80 million pixels is left out with a note, in every format and when Word files and EPUB, Kindle, ODT, web page, Markdown and RTF files are read, as other pictures that large already were. Only the picture's header is read for this.
- ODT files: a picture larger than 64 MB, and a picture written into a web page or Markdown file as text that is too long, are turned down before they are unpacked; a file that is not an ODT file is no longer read whole just to look at its first bytes; nested sections, tables inside table cells and notes all count towards the same depth limit as nested lists, and the XML reader keeps its own limits; a part that declares a document type (DTD) is refused wherever the declaration stands, not only near the start.
- HTML files with many pictures are made with far less memory and faster: the pictures are written straight into the file instead of being held as text first (a 140 MB book with 100 pictures: 0.43 GB instead of 1.08 GB, 1.4 instead of 5.9 seconds). The file is exactly the same as before.
- Should Cancel ever stop a conversion at the very moment a cut-off picture is being rescued, the next pictures are still checked as usual.
- A Kindle book takes less memory while it is converted: its bytes are let go as soon as its parts are read, and the EPUB book made from it in memory is not copied once more.
- A UTF-16 FB2 book is no longer copied whole in memory for the safety check before it is read.
- **Folder…** (and folders on the command line) skips links to files outside the chosen folder, so converting a folder never reads files elsewhere on the computer. A file chosen by name is converted as before.
- A result is written into a new temporary folder of its own inside the result's folder (on Linux and macOS only you can open it), so nothing else can put a link there that would make the program write elsewhere. A Markdown file's pictures folder that is a link to another place is not used. If putting a Markdown file's pictures in place fails half way, the earlier pictures are put back, so the earlier Markdown file and its pictures stay together.

### Changed
- Every result is exactly the same as with 0.18.0, except for the clickable links in DOCX, ODT and RTF files (FB2 and ODT files name the new version number).

## [0.18.0] - 2026-12-19

### Added
- ODT output: books and every other file can become an OpenDocument text file (`.odt`), the own format of LibreOffice Writer, which Word and Google Docs open too. The program writes it itself, without LibreOffice, with the same page size, margins, fonts, headings, page breaks, cover, pictures, tables with joined cells, footnotes and clickable table of contents as the DOCX file, and with all the settings. A new **ODT** button in the window.
- ODT input: an `.odt` file becomes an FB2 book, or, through FB2, any other format. Headings, footnotes and endnotes, bold, italic, struck-out, raised and lowered text, links, lists, quotes, tables with joined cells, pictures, the title, authors and language come along; the table of contents is left out, because the converted book makes its own. The program's own ODT files come back with the same chapters, notes, title and authors.
- **Folder…** can find every kind of file the program reads, not only FB2 books: in Settings, under **When converting many books at once**, choose **Folder… looks for: Every kind of file this program reads**. The default stays **FB2 books only**, as before. On the command line: `--all-kinds`.

### Fixed
- The book information page (Settings: "Add a page about the book") works for books with an annotation longer than 255 characters. The annotation shown in the file's details is shortened to 255 characters, as Word files allow, and ends in "…".
- A Kindle book larger than 512 MB is refused with a clear message before it is read into memory, as books inside zip archives already were.
- When the result cannot be renamed into place because another program holds the old file open, and it is copied in instead, a copy that breaks off half way (for example on a full disk) puts the old file's contents back, so it is never left cut off.
- Cancel pressed at the very moment a finished result is being put in place no longer leaves it half done: the result is completed and reported as saved.
- A Markdown file is put in place only after its pictures, so it never points to pictures that are not there yet.
- Tables in Word, RTF, ODT, EPUB and web page files keep their shape when a whole row consists of cells joined with the cells above it: such a row is left out (FB2 has no empty rows), and the joined cells span one row less, instead of reaching into the rows below.
- A table inside a table cell of an RTF file becomes the text of that cell, as in the other formats, instead of adding its cells to the outer row.
- An EPUB page whose broken markup leaves its text outside the page body is read with that text, instead of coming out empty.
- An FB2 book with paragraphs or a table inside a table cell (which FB2 does not allow, but some books have) keeps that text in the cell, in order and with spaces between the parts, in every format; before, the parts could run together.
- Markdown: bold, italic, links and characters such as `|` show correctly inside tables with joined cells, which are written in HTML. A table whose first row is not a header row is written in HTML too, so its first row stays an ordinary row.

### Changed
- `requirements.txt` lists lxml, which the program uses directly; it was already installed with python-docx.
- The Readme links point to the project's new address, https://github.com/Silent-m/Konvertum.
- Every result in the formats of 0.17.0 is exactly the same as before, byte for byte (FB2 books name the new version number).

## [0.17.0] - 2026-12-19

### Changed
- The program is now called Konvertum. The window title, the About window, the Readme and the Russian window texts use the new name, and the ready-made programs are `Konvertum.exe` (Windows) and `konvertum` (Linux).
- Settings are kept in a `Konvertum` folder (`%APPDATA%\Konvertum` on Windows, `~/.config/Konvertum` on Linux). Choices saved under the old name, in the `FB2Converter` folder, are taken over by themselves at the first start; the old folder is left as it is.
- FB2 books made from Word, EPUB and the other formats name Konvertum as the program that made them, and PDF files name it as their creator. Every other result is exactly the same as in 0.16.1, byte for byte.

## [0.16.1] - 2026-12-19

### Changed
- The Windows program is about 7 MB smaller (about 17 MB instead of 23.7 MB) and starts sooner; the Linux program is smaller too. Parts that the program never uses are no longer packed into it: the code-colouring library Pygments with its font engine (it came in with Markdown on computers where it is installed), OpenSSL (Python's own MD5 and SHA are used instead), test and debugging tools, and unused parts of Python and lxml.
- PDF files are made up to a third faster with ReportLab's own speed-up, rl_accel, now included.
- DOCX and RTF files are made up to a third faster, RTF files are read about a quarter faster, and Kindle books with many links inside are read several times faster (a test book: 1.1 seconds before, 0.3 now).
- Every result is exactly the same as in 0.16.0, byte for byte (FB2 books name the new version number), and all safety limits are as before.

## [0.16.0] - 2026-12-19

### Added
- Web pages: an `.html` or `.htm` file (also a page saved from a browser, with its `_files` folder) becomes an FB2 book, or, through FB2, a DOCX, RTF, PDF, EPUB, TXT or Markdown file, with all the settings. Headings become chapters, footnotes become notes, and pictures, tables, links, quotes, bold and italic text are kept. Menus, scripts, forms, page headers and footers are left out, and when the page marks its main article, only the article is read.
- Markdown: an `.md` file becomes an FB2 book or any other format. Headings become chapters and `[^1]` footnotes become notes; tables, quotes, lists, code, pictures and the title block at the start (`title:`, `author:`) are read.
- Plain text: a `.txt` file becomes an FB2 book or any other format. The encoding (UTF-8, UTF-16, Windows-1251, KOI8-R, DOS 866 or Windows-1252) is found by itself, and so are paragraphs (one line each, separated by empty lines, or broken at a fixed width with an indent), chapters ("Глава 1", "Часть первая", "Chapter 1", "Prologue", Roman numbers), the title and author on the first lines, and `[1]` notes listed at the end.
- RTF: an `.rtf` file becomes an FB2 book or any other format, without LibreOffice. Headings, footnotes and endnotes, bold, italic, underlined, struck-out, raised and lowered text, links, tables with joined cells, PNG and JPEG pictures, the title and the authors come along; the word processor's table of contents is left out.
- Comic books: a `.cbz` file (a zip archive of pictures) becomes a book of its pictures, in page-number order, with the first picture as the cover and the title, series and authors from its `ComicInfo.xml`; it can become an FB2, EPUB, PDF, DOCX or any other file.
- A web page, Markdown, text or RTF file that is alone in a zip archive is read too.
- Word files can now become RTF, PDF, EPUB, TXT, HTML and Markdown files as well as FB2 books, with all the settings.
- The program reads its own HTML, Markdown, TXT and RTF files back with the same chapters, notes, title and authors. Its HTML files now also name the authors in the page's details.
- In the window, **Files…** offers the new kinds of file (also comic books), the line under the buttons says what the chosen file can become, and every file except an FB2 book can become FB2 or any other format but its own. Russian versions of the new window texts and messages.

## [0.15.0] - 2026-12-18

### Added
- Kindle books: a `.mobi`, `.prc`, `.azw` or `.azw3` e-book can be chosen like an EPUB book and becomes an FB2 book, or an EPUB book, or a DOCX, RTF, PDF, TXT, HTML or Markdown file, with all the settings. No other program is needed.
- Both kinds of Kindle book are read: the older Mobipocket kind (most `.mobi` and `.prc` files, and plain-text Palm books) and the newer KF8 kind (`.azw3`, and the newer half of most `.mobi` files made since 2012). Chapters, the table of contents, notes, pictures, links inside the book, bold and italic text, the cover and the book's details come along.
- In older Mobipocket books, which have no heading marks, chapter titles set in big letters become real chapter headings.
- Kindle books inside a zip archive are read too, alone or several together.
- A copy-protected (DRM) Kindle book gives a plain message that it cannot be read, in English or Russian.
- Russian versions of the new window texts.

## [0.14.0] - 2026-12-18

### Added
- HTML: choose **HTML** in the window (on the command line, an output name ending in `.html`, or `-f html`), and the book becomes one web page that any browser opens: cover, title, clickable table of contents, chapters, pictures, tables with joined cells, verse, quotes, and numbered notes at the end with links there and back. The pictures are stored inside the page, so the one file is all that is needed.
- Markdown: choose **MD** (on the command line `.md` or `-f md`), and the book becomes a Markdown text with headings, bold and italic text, quotes, verse, tables, a table of contents with links to the chapters, and the notes as Markdown footnotes. The pictures go into a folder next to the file, named like it with `_files` added.
- EPUB books can become HTML and Markdown files too.
- A Cancel button: while a conversion runs, **Convert** becomes **Cancel**. It stops a book that takes very long, and also a run of many books; books finished before it keep their results, and a half-converted book leaves no file behind.
- Russian versions of the new window texts.

## [0.13.1] - 2026-12-16

### Security
- A Word file that unpacks to more than 512 MB (a "zip bomb": a small file holding gigabytes of packed data) is refused with a plain message, as FB2 and EPUB books already were, instead of filling the computer's memory.
- Pictures in Word files and EPUB books over 80 million pixels are left out for safety, as in FB2 books, and the notes say so.
- Word to FB2 keeps only web, e-mail and phone links (`http`, `https`, `ftp`, `mailto`, `tel`) and links inside the book; links to files on the computer or the network, or to programs, become plain text.
- In PDF files made by this program itself, a web link is kept exactly as written and cannot change the look of the text around it.
- LibreOffice, when chosen in Settings, is looked for only in its usual install folders and in the folders of the system's PATH, never in the current folder.

### Fixed
- A result is written under a temporary name first and gets its real name only when complete: a failed conversion leaves no half-written file and does not harm a file of the same name that was to be replaced.
- When many books are converted, a result never takes the name of one of the books being converted (for example, an EPUB book in a zip next to an FB2 book of the same name); it gets " (2)" instead.
- PDF files made by this program itself: a table with very many columns no longer stops the conversion.
- A damaged Word file or EPUB book that upsets the reader in an unforeseen way gives a plain "not a valid Word file" or "not a valid EPUB book" message; running out of memory gives a "too large to convert" message; on the command line an unforeseen fault gives one short line, and one failing book does not stop a many-book run.

## [0.13.0] - 2026-12-15

### Added
- RTF files without LibreOffice: this program makes them itself, by default. The RTF file holds the same document as the DOCX file: paper size, margins, fonts, font size, headings, page breaks, cover, pictures, tables with joined cells, footnotes, the clickable table of contents and the book's language for spelling and hyphenation. Word, LibreOffice and WordPad open it.
- In Settings, under **RTF, PDF, EPUB and TXT files**, the choice **Make RTF files with:** this program itself (the default) or LibreOffice; on the command line `--rtf-maker builtin` or `--rtf-maker libreoffice`.

### Changed
- No format needs LibreOffice any more unless it is chosen in Settings. If LibreOffice is chosen for RTF, PDF or EPUB files and is not installed, the window offers this program's own maker instead.

## [0.12.0] - 2026-12-15

### Added
- Zip archives: a zip holding an EPUB book is read like the book itself, and a zip holding several FB2 or EPUB books is converted like a folder, each book to its own result.
- EPUB files made by this program itself carry the genres, the book's date and the ISBN, and readers show the cover in their library and as the cover page.
- EPUB line spacing in Settings (on the command line `--epub-spacing`): standard, 1.5, double, or left to the e-book reader. The font chosen in Settings applies to these EPUB files too.

### Changed
- Labels modified, in English and in Russian.
- PDF and EPUB files are now made by this program itself by default, so they need no LibreOffice. LibreOffice can still be chosen in Settings (on the command line `--pdf-maker libreoffice` or `--epub-maker libreoffice`), and RTF still needs it. Files made this way look somewhat different from those of version 0.11.0.
- In Russian, the buttons of the question and message windows are Russian too: the program now draws these windows itself, because the system's follow the Windows language.
- Safer reading of damaged or hostile files: XML entities are refused in UTF-16 books too, Word footnotes and numbering are parsed with safe settings, and a damaged zip archive or an unusual text encoding gives a plain message instead of stopping a many-book run.

## [0.11.0] - 2026-12-15

### Added
- PDF without LibreOffice: in Settings, under **PDF, EPUB and TXT files**, choose to make PDF files with this program itself (on the command line `--pdf-maker builtin`). The pages look like the Word document, with the same paper, margins, fonts and headings. Notes become footnotes at the bottom of their page, the table of contents has page numbers and clickable entries, chapters appear in the PDF reader's bookmarks, and web links are clickable. The fonts are embedded, and Russian and other Cyrillic books show correctly. LibreOffice stays the default.
- If PDF is chosen in the window and LibreOffice is not installed, the window offers the program's own PDF maker.
- Russian versions of all the new window texts and messages.

### Changed
- The Windows program is much smaller (about 20 MB instead of 35 MB): the build leaves out parts it never used, such as a maths library and an AVIF picture reader.
- Russian labels modified.

## [0.10.0] - 2026-12-14

### Added
- EPUB to FB2: choose an EPUB e-book (`.epub`), and it becomes an FB2 book with the same name (on the command line: `fb2_to_docx.py novel.epub`). Chapters come from the book's headings or its table of contents; footnotes and endnotes become notes; pictures, tables (with joined cells), verse, quotes, links, lists and bold or italic text are kept. The title, authors, translators, annotation, series, publisher, ISBN and cover come from the book's details. The book's own cover, title, contents and notes pages are not repeated in the text. The FB2 books it writes pass the official FB2 schema check.
- EPUB to Word, RTF, PDF or TXT: choose an EPUB book and then DOCX, RTF, PDF or TXT instead of FB2 (on the command line, give an output name such as `novel.docx`). The book goes through FB2, so all the settings apply.
- The window has a new FB2 button. It is chosen by itself for a Word file or an EPUB book, and it cannot be chosen for FB2 books.
- A copy-protected (DRM) EPUB gives a plain message saying it cannot be read.
- Russian versions of all the new window texts and messages.

## [0.9.0] - 2026-12-14

### Added
- Word to FB2: choose a Word file (`.docx`), and it becomes an FB2 book with the same name (on the command line: `fb2_to_docx.py story.docx`). Headings become chapters and sections, footnotes and endnotes become notes, and pictures, tables (with joined cells), quotes, links, lists and bold or italic text are kept. The title, authors, language and annotation come from the Word file's details. The FB2 books it writes pass the official FB2 schema check. A Word file made by this program from an FB2 book comes back without its table of contents, title page and book information page.
- The window remembers the format and the folders of the last successful conversion: at the next start that format is already chosen, and the file dialogs open in the last folders. The first time everything is as before.
- A ready-made Linux program (`fb2converter`) on the download page, next to the Windows one.
- Russian versions of all the new window texts and messages.

### Changed
- Russian labels modified.

## [0.8.0] - 2026-12-14

### Added
- Plain-text output: choose TXT in the window, or give a `.txt` output name. The text keeps the headings, verse, quotes (indented) and tables (cells separated by ` | `), and the notes come at the end as `[1] text`. The encoding is chosen in Settings (on the command line `--encoding`): UTF-8 (the default), UTF-8 with a signature for old Windows programs, Windows-1251, KOI8-R or UTF-16. Characters the chosen encoding cannot hold become `?`, and the program says how many different ones were replaced.
- EPUB files made by this program itself, without LibreOffice, chosen in Settings (on the command line `--epub-maker builtin`). The e-book has one part per chapter, the book's table of contents in the reader's menu, pop-up notes with a link back, clickable web links, joined table cells, the cover, and the series, translator, annotation and publisher in its details. It passes the official EPUB checker (epubcheck) without errors. LibreOffice stays the default, so EPUB files come out as before unless you choose otherwise.
- If you choose EPUB in the window and LibreOffice is not installed, the window offers to make the EPUB with this program itself instead.
- Russian versions of all the new window texts.

## [0.7.0] - 2026-12-14

### Added
- Page and text choices in Settings (on the command line `--font`, `--font-size`, `--margins`, `--paper`): one font for all text, the size of the body text (headings grow in proportion), the page margins and the paper size (A4, A5, B5 or US Letter). They start at today's values: Word's standard fonts, 11 points, 2 cm and A4.
- A page about the book, after the cover: series and number, translator, publisher, city, year, ISBN and the annotation, with labels in the book's language for Russian books and books in closely related languages. The annotation and series also go into the file's details. Off unless chosen in Settings (`--info-page`).
- The cover as the picture Windows Explorer shows for the .docx file, instead of a blank page. Off unless chosen in Settings (`--cover-thumbnail`).
- Russian versions of all the new window texts.

### Fixed
- Joined table cells (`colspan` and `rowspan`) come out joined, so such tables keep their shape. Tables without joined cells are unchanged.

## [0.6.0] - 2026-12-13

### Added
- Many books at once: choose several files or a whole folder (with its subfolders). The results can be named from the book's own details, for example with a folder for each author and the titles inside (in Settings; on the command line with `--names`). Books that cannot be converted are listed at the end; the others are converted anyway. If some results already exist, you choose whether to replace or keep them.
- A Settings menu next to Help, with these choices, all off by default so books come out as before:
  - how many heading levels the table of contents lists: 1, 2, 3 or all;
  - start each chapter, or each heading down to level 2 or 3, on a new page;
  - leave out all pictures;
  - leave out the cover and the book's title and authors at the start;
  - table of contents links in blue and underlined.
- If you choose RTF, PDF or EPUB in the window and LibreOffice, which these formats need, is not installed, the window says so and offers to open the LibreOffice download page. The error message for these formats gives the same link.
- Window language, in Settings: English (the default) or Russian. The window changes at once and the choice is remembered for the next start. In Russian, Help > Readme shows a Russian Readme, and the notes about pictures, repairs and errors are in Russian too.

### Changed
- The Settings, Readme and About windows, and the program's messages, open over the middle of the main window instead of the top left corner of the screen.

## [0.5.0] - 2026-12-13

### Added
- Pictures in formats Word cannot show, such as WebP, are converted to PNG. Pictures that are cut off in the book file are shown as far as they go.
- When pictures are left out, the window lists each one and says why: missing from the book file, damaged, an SVG drawing, or inside a note. On the command line the same explanations are printed as warnings.
- EPUB output, for e-book readers and phones (needs LibreOffice, like RTF and PDF). The e-book carries the book's title, authors and language.
- Slightly broken book files are repaired instead of refused: a wrong or missing encoding line (for example a windows-1251 book that does not say so), a stray `&`, web-page character codes such as `&nbsp;`, and invisible control characters. The converter says what it repaired.

### Changed
- Pillow 10.3 or newer is now a requirement. It was only needed for building the program before, and older versions have known security holes in reading pictures.
- When the same note is referenced more than once, only the first reference becomes a footnote. Later references stay a small raised marker such as [1].
- The old Mchat chat logs are no longer stored on GitHub, and the `.mchat` folder is ignored.
- Word no longer asks "This document contains fields that may refer to other files. Do you want to update the fields?" when a converted book is opened. The table of contents is a list of clickable chapter links; page numbers can be added in Word with right-click > Update Field.

### Security
- Book files that declare XML entities are refused. Real FB2 books never use them, and they can be used to make a small file fill the computer's memory ("billion laughs").
- Pictures larger than 80 million pixels are left out, so a tiny file cannot unpack into an enormous picture.
- Plain `.fb2` files larger than 512 MB are refused, like zipped ones already were.
- The output file can no longer be the input file. In the window, the program asks before replacing an existing file, unless you already confirmed it in the Save as dialog.

## [0.4.0] - 2026-12-13

### Added
- Table of contents before the first chapter, for books with at least two chapters. The chapter names are clickable links. Word adds the page numbers when you update the table: it may offer to do this when you open the file, or right-click the table and choose Update Field. `--no-toc` leaves it out.

## [0.3.0] - 2026-12-13

### Added
- Notes become real Word footnotes. `--no-footnotes` keeps the old layout with notes at the end.
- The document language comes from the book's `lang` field, and automatic hyphenation is on.
- Tests (`tests/`, run with `python -m pytest`).

### Changed
- Pages are A4 with 2 cm margins instead of US Letter.
- Long books convert several times faster (a 40,000-paragraph book: 50 s before, 9 s now).
- Poem and stanza titles, and note titles at the end, are no longer headings, so they stay out of the navigation pane and the table of contents.
- Block images are scaled to fit the page height as well as its width.

### Fixed
- Non-breaking spaces are now kept, so initials, numbers and dashes stay together on one line. Before, they were turned into ordinary spaces.
- Paragraphs no longer begin with a stray space when the FB2 file is laid out with indentation.
- A small picture inside a line of text that cannot be shown is now reported with a warning. Before, it was dropped without any notice.

## [0.2.0] - 2026-12-09

### Added
- Window interface (`fb2_gui.py`) for choosing the input file, the output format and the output path.
- RTF and PDF output through LibreOffice. The format follows the output extension, or the `-f/--format` option.
- Application icon (`make_icon.py`) and a Windows executable build script (`build_exe.bat`).
- Help menu with a Readme viewer and an About window showing the version and the ISM logo (`make_logo.py`).
- Linux executable build script (`build_linux.sh`) with a launcher entry.

### Changed
- Body paragraphs are justified.
- Unreadable input files and invalid XML now produce a short error message instead of a traceback.
- The same applies to encrypted zips and too deeply nested sections; corrupt embedded images are skipped with a warning.
- A missing output folder is created.
- Zipped input larger than 512 MB unpacked is rejected.
- Faster conversion of large tables and of books with many images; plain runs no longer carry empty formatting.

### Fixed
- Superscript text (`sup`, note references) is now kept. Before, it was lost in the output.
- A cover page without a usable image no longer leaves a blank first page.

## [0.1.0] - 2026-12-06

### Added
- Initial FB2 to DOCX converter (`fb2_to_docx.py`).
- Input from `.fb2` and `.fb2.zip` files, respecting the file's declared encoding.
- Book title and authors written to the document properties, plus an optional title page.
- Cover image support.
- Nested sections mapped to Heading 1–9.
- Inline formatting: bold, italic, strikethrough, superscript, subscript and code.
- Subtitles, epigraphs, citations, poems, stanzas, text authors and dates.
- Block images (scaled to fit the page width) and inline images.
- Tables, with bold header cells.
- Note references as superscript markers, and additional bodies such as notes after a page break.
