# Changelog

All notable changes to this project are documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project uses [Semantic Versioning](https://semver.org/).

## [0.2.0]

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
- Superscript (`sup`, note references) was lost in the output.
- A cover page without a usable image no longer leaves a blank first page.

## [0.1.0]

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
