# FB2 to DOCX

A small tool that converts FictionBook 2 (`.fb2`) e-books to Microsoft Word (`.docx`), RTF or PDF documents. It has a command line and a simple window interface.

## Requirements

- Python 3.8 or newer
- [python-docx](https://python-docx.readthedocs.io/) 1.1 or newer
- [LibreOffice](https://www.libreoffice.org/), only for RTF and PDF output
- tkinter, only for the window interface. It is included with Python on Windows and macOS. On Linux you may need to install it separately, for example `sudo apt install python3-tk`.

```
pip install -r requirements.txt
```

## Usage

```
python fb2_to_docx.py book.fb2                # writes book.docx
python fb2_to_docx.py book.fb2.zip            # zipped input is supported
python fb2_to_docx.py book.fb2 out/my.docx    # explicit output path
python fb2_to_docx.py book.fb2 book.pdf       # the output extension sets the format
python fb2_to_docx.py -f rtf book.fb2         # writes book.rtf
```

If you don't give an output path, the output file is written next to the input. The `.fb2` and `.zip` extensions are removed from the name.

### Window interface

```
python fb2_gui.py
```

Choose the input file and the output format (DOCX, RTF or PDF). Then pick where to save the result, or keep the suggested path, and click **Convert**.

## What is converted

| FB2 element                                            | DOCX result                                  |
|--------------------------------------------------------|----------------------------------------------|
| `book-title`, `author`                                 | Document properties; title page if the first body has no title |
| `coverpage`                                            | Centered cover image followed by a page break |
| `section` / `title`                                    | Headings, one level per nesting depth (max 9) |
| `p`, `v`                                               | Paragraphs                                   |
| `strong`, `emphasis`, `strikethrough`, `sup`, `sub`    | Bold, italic, strikethrough, superscript, subscript |
| `code`                                                 | Courier New font                             |
| `subtitle`                                             | Centered bold paragraph                      |
| `epigraph`, `cite`                                     | "Quote" paragraph style                      |
| `poem`, `stanza`                                       | Verse lines, with a blank line after each stanza |
| `text-author`, `date`                                  | Right-aligned italic paragraph               |
| `empty-line`                                           | Empty paragraph                              |
| `image` (block)                                        | Centered picture, scaled down to at most 6 inches wide |
| `image` (inline)                                       | Small picture, 0.25 inches high              |
| `table` (`tr`, `th`, `td`)                             | Table with the "Table Grid" style; `th` cells are bold |
| `a type="note"`                                        | Superscript reference marker                 |
| Additional bodies (e.g. `notes`)                       | Placed after a page break; a "Notes" heading is added if the notes body has no title |

The file's declared encoding (for example UTF-8 or windows-1251) is respected.

## Limitations

- Footnotes are not real Word footnotes. References are superscript text, and the notes appear as a separate section at the end.
- Links are not clickable.
- Table `colspan` and `rowspan` are ignored.
- Images in formats python-docx cannot read are skipped, with a warning printed to stderr. Supported formats are JPEG, PNG, GIF, BMP and TIFF.
- No table of contents is generated. You can insert one in Word, because the chapters use the built-in heading styles.
- Only the first `.fb2` file inside a zip archive is converted.
- RTF and PDF files are created from the DOCX output by LibreOffice, so their layout follows LibreOffice's rendering.

## License

This project is released under the [MIT License](LICENSE).

The license covers this tool's source code only. It grants no rights to the books you convert. Make sure you have the right to convert and share any book you process.
