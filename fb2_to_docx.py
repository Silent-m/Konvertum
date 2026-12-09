#!/usr/bin/env python3
"""Convert an FB2 (FictionBook 2) file to DOCX, RTF or PDF.

RTF and PDF output require LibreOffice.

Usage:
    python fb2_to_docx.py book.fb2 [output.docx|output.rtf|output.pdf]
    python fb2_to_docx.py -f pdf book.fb2
"""
import argparse
import base64
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.shared import Inches

__version__ = "0.2.0"
FORMATS = ("docx", "rtf", "pdf")
MAX_IMAGE_WIDTH = Inches(6)
MAX_FB2_SIZE = 512 * 1024 * 1024  # unpacked size limit for zipped input (zip bomb guard)
INLINE_TAGS = {
    "strong": "bold",
    "emphasis": "italic",
    "strikethrough": "strike",
    "sup": "superscript",
    "sub": "subscript",
    "code": "code",
}


def local(tag):
    """Strip the XML namespace from a tag name."""
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def get_href(el):
    for key, value in el.attrib.items():
        if local(key) == "href":
            return value.lstrip("#")
    return None


def clean(text):
    return re.sub(r"\s+", " ", text)


def plain_text(el):
    return clean("".join(el.itertext())).strip()


def find(el, *path):
    """Find a descendant by local tag names, ignoring namespaces."""
    for name in path:
        if el is None:
            return None
        el = next((c for c in el if local(c.tag) == name), None)
    return el


class Converter:
    def __init__(self, root):
        self.root = root
        self.doc = Document()
        # Kept as base64 text and decoded on use, so unused or corrupt images cost nothing.
        self.binaries = {
            b.get("id"): b.text or ""
            for b in root
            if local(b.tag) == "binary" and b.get("id")
        }

    def binary(self, el):
        """Decoded data for an <image> element, or None if missing or corrupt."""
        text = self.binaries.get(get_href(el))
        if not text:
            return None
        try:
            return base64.b64decode(text)
        except ValueError as exc:
            print(f"Warning: skipped image {get_href(el)!r}: {exc}", file=sys.stderr)
            return None

    # ---------- inline content ----------
    def put(self, par, text, fmt):
        text = clean(text)
        if not text:
            return
        run = par.add_run(text)
        if "bold" in fmt:
            run.bold = True
        if "italic" in fmt:
            run.italic = True
        if "strike" in fmt:
            run.font.strike = True
        if "superscript" in fmt:  # superscript and subscript share one XML element
            run.font.superscript = True
        elif "subscript" in fmt:
            run.font.subscript = True
        if "code" in fmt:
            run.font.name = "Courier New"

    def add_runs(self, par, el, fmt=frozenset()):
        if el.text:
            self.put(par, el.text, fmt)
        for child in el:
            tag = local(child.tag)
            if tag == "image":
                data = self.binary(child)
                if data:
                    try:
                        par.add_run().add_picture(io.BytesIO(data), height=Inches(0.25))
                    except Exception:
                        pass
            else:
                new_fmt = fmt
                if tag in INLINE_TAGS:
                    new_fmt = fmt | {INLINE_TAGS[tag]}
                elif tag == "a" and child.get("type") == "note":
                    new_fmt = fmt | {"superscript"}
                self.add_runs(par, child, new_fmt)
            if child.tail:
                self.put(par, child.tail, fmt)

    def para(self, el, style=None, align=None, fmt=frozenset()):
        par = self.doc.add_paragraph(style=style)
        self.add_runs(par, el, fmt)
        if align is not None:
            par.alignment = align
        return par

    # ---------- block content ----------
    def image(self, el):
        """Add a centered block image; return True if one was added."""
        data = self.binary(el)
        if not data:
            return False
        par = self.doc.add_paragraph()
        try:
            pic = par.add_run().add_picture(io.BytesIO(data))
        except Exception as exc:
            par._element.getparent().remove(par._element)  # drop the empty paragraph
            print(f"Warning: skipped image {get_href(el)!r}: {exc}", file=sys.stderr)
            return False
        if pic.width > MAX_IMAGE_WIDTH:
            pic.height = int(pic.height * MAX_IMAGE_WIDTH / pic.width)
            pic.width = MAX_IMAGE_WIDTH
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return True

    def table(self, el):
        rows = [r for r in el if local(r.tag) == "tr"]
        if not rows:
            return
        cols = max(len(list(r)) for r in rows) or 1
        table = self.doc.add_table(rows=len(rows), cols=cols)
        table.style = "Table Grid"
        for row_el, row in zip(rows, table.rows):
            for cell_el, cell in zip(row_el, row.cells):  # one cell lookup per row
                fmt = frozenset({"bold"}) if local(cell_el.tag) == "th" else frozenset()
                self.add_runs(cell.paragraphs[0], cell_el, fmt)

    def block(self, el, depth, style=None):
        for child in el:
            tag = local(child.tag)
            if tag == "section":
                self.block(child, depth + 1)
            elif tag == "title":
                text = " ".join(plain_text(p) for p in child if local(p.tag) == "p")
                if text:
                    self.doc.add_heading(text, level=min(depth, 9))
            elif tag == "p":
                self.para(child, style, WD_ALIGN_PARAGRAPH.JUSTIFY)
            elif tag == "v":
                self.para(child, style)
            elif tag == "subtitle":
                self.para(child, align=WD_ALIGN_PARAGRAPH.CENTER, fmt=frozenset({"bold"}))
            elif tag == "empty-line":
                self.doc.add_paragraph()
            elif tag == "image":
                self.image(child)
            elif tag in ("epigraph", "cite"):
                self.block(child, depth, "Quote")
            elif tag in ("poem", "annotation"):
                self.block(child, depth, style)
            elif tag == "stanza":
                self.block(child, depth, style)
                self.doc.add_paragraph()
            elif tag in ("text-author", "date"):
                self.para(child, style, WD_ALIGN_PARAGRAPH.RIGHT, frozenset({"italic"}))
            elif tag == "table":
                self.table(child)

    # ---------- document ----------
    def convert(self):
        info = find(self.root, "description", "title-info")
        book_title = plain_text(find(info, "book-title")) if find(info, "book-title") is not None else ""
        authors = []
        if info is not None:
            for a in (c for c in info if local(c.tag) == "author"):
                name = " ".join(
                    plain_text(n) for n in a
                    if local(n.tag) in ("first-name", "middle-name", "last-name")
                )
                if name:
                    authors.append(name)

        self.doc.core_properties.title = book_title
        self.doc.core_properties.author = ", ".join(authors)

        cover = find(info, "coverpage")
        if cover is not None:
            added = [self.image(img) for img in cover if local(img.tag) == "image"]
            if any(added):
                self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

        bodies = [b for b in self.root if local(b.tag) == "body"]
        for i, body in enumerate(bodies):
            if i == 0 and find(body, "title") is None:
                if book_title:
                    self.doc.add_heading(book_title, level=0)
                if authors:
                    self.doc.add_paragraph(", ".join(authors)).alignment = WD_ALIGN_PARAGRAPH.CENTER
            if i > 0:
                self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
                if find(body, "title") is None and body.get("name") == "notes":
                    self.doc.add_heading("Notes", level=1)
            self.block(body, 0)
        return self.doc


class ConversionError(Exception):
    """A conversion problem that can be reported to the user."""


def read_fb2(path):
    if zipfile.is_zipfile(path):
        with zipfile.ZipFile(path) as zf:
            name = next((n for n in zf.namelist() if n.lower().endswith(".fb2")), None)
            if name is None:
                raise ConversionError(f"No .fb2 file found inside {path}")
            if zf.getinfo(name).file_size > MAX_FB2_SIZE:
                raise ConversionError(f"{name} inside {path} is too large to convert")
            return zf.read(name)
    return Path(path).read_bytes()


def default_output(src, fmt="docx"):
    """Output path next to src, without the .fb2/.zip extensions."""
    src = Path(src)
    return src.with_name(re.sub(r"(\.fb2)?(\.zip)?$", "", src.name, flags=re.I) + "." + fmt)


def find_soffice():
    for name in ("soffice", "libreoffice"):
        path = shutil.which(name)
        if path:
            return path
    for path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(path).exists():
            return path
    return None


def convert_file(src, out):
    """Convert src (.fb2 or .fb2.zip) to out; the format follows out's extension."""
    src, out = Path(src), Path(out)
    fmt = out.suffix.lower().lstrip(".")
    if fmt not in FORMATS:
        raise ConversionError(f"Unsupported output format {out.suffix!r}; use .docx, .rtf or .pdf")
    try:
        root = ET.fromstring(read_fb2(src))  # honours the file's declared encoding
    except (OSError, zipfile.BadZipFile, RuntimeError) as exc:  # RuntimeError: encrypted zip
        raise ConversionError(f"Cannot read {src}: {exc}") from exc
    except ET.ParseError as exc:
        raise ConversionError(f"{src} is not a valid FB2 file: {exc}") from exc
    try:
        doc = Converter(root).convert()
    except RecursionError as exc:
        raise ConversionError(f"{src} is nested too deeply to convert.") from exc
    out.parent.mkdir(parents=True, exist_ok=True)
    if fmt == "docx":
        doc.save(out)
        return out

    soffice = find_soffice()
    if soffice is None:
        raise ConversionError("RTF and PDF output need LibreOffice, which was not found.")
    with tempfile.TemporaryDirectory() as tmp:
        tmp_docx = Path(tmp) / "book.docx"
        doc.save(tmp_docx)
        cmd = [
            soffice,
            f"-env:UserInstallation={(Path(tmp) / 'profile').as_uri()}",  # works even if LibreOffice is open
            "--headless", "--convert-to", fmt, "--outdir", tmp, str(tmp_docx),
        ]
        env = os.environ.copy()
        if getattr(sys, "frozen", False) and "LD_LIBRARY_PATH" in env:
            # A PyInstaller build on Linux points this at its own libraries, which can crash LibreOffice.
            orig = env.pop("LD_LIBRARY_PATH_ORIG", None)
            if orig:
                env["LD_LIBRARY_PATH"] = orig
            else:
                del env["LD_LIBRARY_PATH"]
        try:
            result = subprocess.run(
                cmd, capture_output=True, text=True, errors="replace", timeout=300, env=env,
                stdin=subprocess.DEVNULL,  # a windowed .exe has no stdin
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise ConversionError(f"LibreOffice failed: {exc}") from exc
        produced = Path(tmp) / f"book.{fmt}"
        if not produced.exists():
            details = (result.stderr or result.stdout).strip()
            raise ConversionError(f"LibreOffice could not create the {fmt.upper()} file. {details}")
        shutil.move(str(produced), str(out))
    return out


def main():
    ap = argparse.ArgumentParser(description="Convert FB2 to DOCX, RTF or PDF")
    ap.add_argument("input", help="input .fb2 or .fb2.zip file")
    ap.add_argument("output", nargs="?",
                    help="output file; its extension (.docx, .rtf or .pdf) sets the format")
    ap.add_argument("-f", "--format", choices=FORMATS, default="docx",
                    help="output format when no output file is given (default: docx)")
    args = ap.parse_args()

    out = Path(args.output) if args.output else default_output(args.input, args.format)
    try:
        convert_file(args.input, out)
    except (ConversionError, OSError) as exc:
        sys.exit(f"Error: {exc}")
    print(f"Saved {out}")


if __name__ == "__main__":
    main()
