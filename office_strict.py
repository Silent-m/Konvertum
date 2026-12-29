"""Word files saved as "Strict Open XML Document". Word offers this kind of .docx beside the ordinary one. The text is
kept in the same way, but the name spaces have other addresses, sides are called start and end, and sizes carry units.
ordinary() makes an ordinary .docx of such a file, in memory, which the Word reader then reads."""
import io
import re
import zipfile

from lxml import etree

from zip_limits import open_zip

STRICT = b"http://purl.oclc.org/ooxml/"
ADDRESS = re.compile(rb"((?:\bxmlns(?::[\w.-]+)?|\bType|\buri)\s*=\s*[\"'])http://purl\.oclc\.org/ooxml/(\w+)/([\w/-]*)")
OTHER_NAMES = {b"extendedProperties": b"extended-properties", b"customProperties": b"custom-properties"}
CORE = b"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
SIDES = {"start": "left", "end": "right"}
WITH_SIDES = {W + name for name in ("tblBorders", "tcBorders", "tblCellMar", "tcMar")}  # hold elements named after the sides
MEASURE = re.compile(r"^(-?\d{1,6}(?:\.\d{1,6})?)(pt|in|cm|mm|pc|pi)$")
PERCENT = re.compile(r"^(-?\d{1,6}(?:\.\d{1,6})?)%$")
POINTS = {"pt": 1, "in": 72, "cm": 72 / 2.54, "mm": 72 / 25.4, "pc": 12, "pi": 12}
LENGTHS = {W + name for name in ("spacing", "trHeight", "defaultTabStop")}  # their attribute val is a size, too
HALF_POINTS = {W + name for name in ("sz", "szCs", "kern", "position", "hps", "hpsRaise", "hpsBaseText")}  # others: twentieths


def is_strict(src):
    """True for a .docx file saved in Word's "Strict Open XML" variant."""
    try:
        with open_zip(src) as zf:
            return STRICT in zf.read("_rels/.rels")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False


def usual_address(match):
    before, kind, name = match.groups()
    if name == b"relationships/metadata/core-properties":
        return before + CORE
    name = b"/".join(OTHER_NAMES.get(part, part) for part in name.split(b"/"))
    return before + b"http://schemas.openxmlformats.org/" + kind + b"/2006/" + name


def usual_values(root):
    """Give the elements below root the names and numbers of an ordinary Word file."""
    for el in root.iter(etree.Element):
        if el.tag in WITH_SIDES:
            for side in el:
                if isinstance(side.tag, str) and side.tag.removeprefix(W) in SIDES:
                    side.tag = W + SIDES[side.tag.removeprefix(W)]
        elif el.tag == W + "ind":
            for name, value in list(el.attrib.items()):
                usual = re.sub(r"^(start|end)(?=$|Chars$)", lambda m: SIDES[m[1]], name.removeprefix(W))
                if W + usual != name:
                    del el.attrib[name]
                    el.set(W + usual, value)
        elif el.tag in (W + "jc", W + "tab") and el.get(W + "val") in SIDES:
            el.set(W + "val", SIDES[el.get(W + "val")])
        for name, value in el.attrib.items():
            if name.startswith(W):
                found = MEASURE.match(value)
                if found and name != W + "styleId" and (name != W + "val" or el.tag in LENGTHS | HALF_POINTS):
                    size = float(found[1]) * POINTS[found[2]] * (2 if el.tag in HALF_POINTS else 20)
                    el.set(name, str(round(size)))
                elif PERCENT.match(value) and name == W + "w":
                    el.set(name, str(round(float(value[:-1]) * 50)))
                    el.set(W + "type", "pct")
            elif el.tag.startswith(A) and PERCENT.match(value):
                el.set(name, str(round(float(value[:-1]) * 1000)))


def ordinary(src):
    """The Word file src, saved as "Strict Open XML", as an ordinary .docx file (a file object)."""
    out = io.BytesIO()
    with open_zip(src) as zf, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as copy:
        for info in zf.infolist():
            data = zf.read(info)
            if info.filename.lower().endswith((".xml", ".rels")) and STRICT in data:
                data = ADDRESS.sub(usual_address, data)
                if info.filename.startswith("word/") and info.filename.endswith(".xml"):
                    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
                    usual_values(root)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            copy.writestr(info, data)
    out.seek(0)
    return out
