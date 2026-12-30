"""Fields of Word documents that show something but keep no text for it: tick boxes and drop-down lists of older forms,
signs, formulas written in a field (EQ), automatic numbers, and the words of a button. Word works them out each time it
opens the document. The readers of .docx, .doc and RTF files and of ODT files made from them ask this module what such a
field shows."""
import re

from lxml import etree

import book_extras as extras
import fb2_math
import symbol_fonts
from zip_limits import is_number

KINDS = {"FORMCHECKBOX", "FORMDROPDOWN", "SYMBOL", "MACROBUTTON", "GOTOBUTTON", "AUTONUM", "AUTONUMLGL", "AUTONUMOUT",
         "LISTNUM", "EQ"}  # the fields that keep no text
TICKED, UNTICKED = "☒", "☐"  # as the tick boxes of newer forms have them
MAX_EQ = 5000  # characters of a formula in a field
MAX_PARTS = 40  # of such a formula inside each other
MAX_ITEMS = 1000  # of a drop-down list
WORDS = re.compile(r'"((?:\\.|[^"\\])*)"|(\S+)')
LEVELS = 9
LIST_FORMS = ("{0})", "{1})", "{2})", "({0})", "({1})", "({2})", "{0}.", "{1}.", "{2}.")  # Word's usual ones for LISTNUM


class Form:
    """What a field of an older form holds. kind: "check" or "list"; chosen: True or False, or the number of the choice."""

    def __init__(self, kind, chosen, items=()):
        self.kind, self.chosen, self.items = kind, chosen, items

    def text(self):
        if self.kind == "check":
            return TICKED if self.chosen else UNTICKED
        return self.items[self.chosen] if 0 <= self.chosen < len(self.items) else ""


def name_of(instruction):
    found = re.match(r"\s*([A-Za-z]+)", instruction)
    return found[1].upper() if found else ""


def switch(instruction, letter):
    """The value of the switch \\letter in the instruction: "" if it has none, None if there is no such switch."""
    found = re.search(rf'\\{letter}(?![A-Za-z])\s*(?:"([^"]*)"|([^\s"\\]\S*))?', instruction, re.I)
    return None if found is None else found[1] or found[2] or ""


class Shown:
    """Finds what the fields of one document show. It keeps count of the numbers that some of them give."""

    def __init__(self):
        self.heading = 0  # the level of the last heading with an automatic number
        self.auto = []  # the numbers reached by AUTONUM and the like, one for each level
        self.lists = {}  # the name of a list of LISTNUM fields -> its numbers

    def parts(self, instruction, form=None, level=0):
        """What a field without a text of its own shows, as a list of ("text", text) and ("math", formula of Word).
        form: the Form that comes with it; level: that of its paragraph if it is a heading, from 1 on."""
        kind = name_of(instruction)
        if kind in ("FORMCHECKBOX", "FORMDROPDOWN"):
            return texts(form.text() if form else "")
        if kind == "SYMBOL":
            return texts(symbol(instruction))
        if kind in ("MACROBUTTON", "GOTOBUTTON"):
            found = re.match(r"\s*\S+\s+\S+\s(.*)", instruction, re.S)
            return texts(found[1].strip() if found else "")
        if kind in ("AUTONUM", "AUTONUMLGL", "AUTONUMOUT"):
            return texts(self.number(kind, instruction, level))
        if kind == "LISTNUM":
            return texts(self.list_number(instruction))
        if kind == "EQ" and len(instruction) <= MAX_EQ and not extras.reading_field(instruction):  # the readers do these
            return equation(instruction.strip()[2:])
        return []

    def number(self, kind, instruction, level):
        if not level:  # a paragraph of ordinary text is counted one level below the heading before it
            level = min(self.heading + 1, LEVELS) if self.auto else 1
        else:
            self.heading = level
        self.auto = (self.auto + [0] * LEVELS)[:level]
        self.auto[-1] += 1
        if kind == "AUTONUMOUT":
            return counted(self.auto[-1], ("{3}.", "{4}.", "{0}.", "{1})", "({0})", "({1})", "({2})", "({1})", "({2})")[level - 1])
        end = switch(instruction, "s") or "."
        if kind == "AUTONUM":
            return f"{self.auto[-1]}{end[:1]}"
        return end[:1].join(str(max(n, 1)) for n in self.auto) + (end[:1] if switch(instruction, "e") is None else "")

    def list_number(self, instruction):
        found = re.match(r'\s*LISTNUM\s+(?:"([^"]*)"|([^\s\\"]\S*))', instruction, re.I)
        name = ((found[1] or found[2]) if found else "").lower() or "numberdefault"
        if len(self.lists) > MAX_ITEMS:
            return ""
        reached = self.lists.setdefault(name, [0])
        level, start = (int(value) if value and value.isdecimal() and len(value) < 6 else None
                        for value in (switch(instruction, "l"), switch(instruction, "s")))
        level = max(1, min(level or len(reached), LEVELS))
        self.lists[name] = reached = (reached + [0] * LEVELS)[:level]
        reached[-1] = reached[-1] + 1 if start is None else start
        if name == "legaldefault":
            return ".".join(str(max(n, 1)) for n in reached) + "."
        if name == "outlinedefault":
            return counted(reached[-1], ("{3}.", "{4}.", "{0}.", "{1})", "({0})", "({1})", "({2})", "({1})", "({2})")[level - 1])
        return counted(reached[-1], LIST_FORMS[level - 1])


def counted(n, form):
    """form with the number n in it: {0} as a figure, {1} as a letter, {2} as a Roman number, {3} and {4} the same in capitals."""
    return form.format(n, *(extras.page_number(n, kind) for kind in ("lowerLetter", "lowerRoman", "upperRoman", "upperLetter")))


def texts(text):
    text = re.sub("[\x00-\x08\x0b-\x1f\ufffe\uffff\ud800-\udfff]", "", text)
    return [("text", text)] if text.strip() else []


def symbol(instruction):
    """The sign of a field such as SYMBOL 254 \\f "Wingdings"."""
    found = re.match(r'\s*SYMBOL\s+"?(0x[0-9a-f]{1,6}|\d{1,7}|\S)"?', instruction, re.I)
    if not found:
        return ""
    code = found[1]
    code = int(code, 16) if code[:2].lower() == "0x" else int(code) if code.isdecimal() else ord(code)
    sign = symbol_fonts.sign(switch(instruction, "f"), code)
    if sign:
        return sign
    if switch(instruction, "u") is None and switch(instruction, "j") is None and code < 256:
        return bytes([code]).decode("cp1252", "ignore")
    return chr(code) if 32 <= code < 0xD800 or 0xE000 <= code < 0x110000 else ""


# ---------- formulas ----------
def m(name, *inside, **settings):
    """An element of a formula of Word. settings: its properties, such as chr="∑"."""
    el = etree.Element("{%s}%s" % (fb2_math.M, name), nsmap={"m": fb2_math.M})
    if settings:
        props = etree.SubElement(el, "{%s}%sPr" % (fb2_math.M, name))
        for key, value in settings.items():
            etree.SubElement(props, "{%s}%s" % (fb2_math.M, key)).set("{%s}val" % fb2_math.M, value)
    for part in inside:
        el.append(part) if etree.iselement(part) else el.extend(part)
    return el


def letters(text):
    run = m("r", m("t"))
    run[0].text = text
    return run


SPECIAL = re.compile(r"\\([A-Za-z]{1,2})(-?\d*)|\\(.)|([(),;])|([^\\(),;]+)", re.S)
CLOSING = {"(": ")", "[": "]", "{": "}", "<": ">", "⟨": "⟩"}
CIRCLES = "○◯〇"
CIRCLED = {**{str(n): chr(0x2460 + n - 1) for n in range(1, 21)}, **{str(n): chr(0x3251 + n - 21) for n in range(21, 36)},
           **{chr(65 + n): chr(0x24B6 + n) for n in range(26)}, **{chr(97 + n): chr(0x24D0 + n) for n in range(26)}}


class Equation:
    """Reads the formula of an EQ field, such as \\f(1,2), into the elements of a formula of Word."""

    def __init__(self, text):
        self.pieces = SPECIAL.findall(re.sub(r'\\\*\s*(?:"[^"]*"|\S+)', "", text))
        self.at = 0
        self.separator = self.find_separator(text)

    @staticmethod
    def find_separator(text):
        """"," or ";": which of them stands between the parts depends on the country of the author."""
        depth, found = 0, set()
        for sign in re.findall(r"\\.|[(),;]", text, re.S):
            depth += (sign == "(") - (sign == ")")
            if sign in (",", ";") and depth:
                found.add(sign)
        return ";" if ";" in found else ","

    def items(self, depth=0, inside=False):
        """The elements up to the end of the part; inside: it ends with a separator or a closing bracket."""
        found = []
        while self.at < len(self.pieces):
            name, _, sign, mark, text = self.pieces[self.at]
            if inside and (mark == ")" or mark == self.separator):
                break
            self.at += 1
            if name and depth < MAX_PARTS:
                self.command(name.lower(), found, depth)
            elif mark == "(" and depth < MAX_PARTS:
                found += [letters("("), *self.items(depth + 1, True)]
                while self.at < len(self.pieces) and self.pieces[self.at][3] == self.separator:
                    self.at += 1
                    found += [letters(self.separator), *self.items(depth + 1, True)]
                if self.at < len(self.pieces):
                    self.at += 1
                    found.append(letters(")"))
            elif (sign + mark + text).strip(" " if inside else None):
                found.append(letters(sign + mark + (text if found else text.lstrip())))
        return found

    def arguments(self, depth):
        """The parts in the brackets that follow, each as a list of elements; none if there are no brackets."""
        while self.at < len(self.pieces) and self.pieces[self.at][4] and not self.pieces[self.at][4].strip():
            self.at += 1
        if self.at >= len(self.pieces) or self.pieces[self.at][3] != "(":
            return []
        self.at += 1
        found = [self.items(depth + 1, True)]
        while self.at < len(self.pieces) and self.pieces[self.at][3] == self.separator:
            self.at += 1
            found.append(self.items(depth + 1, True))
        self.at += 1
        return found

    def switches(self):
        """[(name, number, sign that follows)] of the settings between a command and its brackets."""
        found = []
        while self.at < len(self.pieces) and (self.pieces[self.at][0] or self.pieces[self.at][4] and not self.pieces[self.at][4].strip()):
            name, number = self.pieces[self.at][:2]
            self.at += 1
            if not name:
                continue
            sign = ""
            if name.lower() in ("bc", "lc", "rc", "fc", "vc") and self.at < len(self.pieces):  # \bc\[ or \lc\{
                sign = self.pieces[self.at][2]
                if sign:
                    self.at += 1
                elif self.pieces[self.at][0] and len(self.pieces[self.at][0]) == 1:
                    sign = self.pieces[self.at][0]
                    self.at += 1
            found.append((name.lower(), number, sign))
        return found

    def command(self, name, found, depth):
        said = self.switches()
        names = [switch_name for switch_name, _, _ in said]
        parts = self.arguments(depth)
        first, second = (parts + [[], []])[:2]
        if name == "f" and parts:
            found.append(m("f", m("num", first), m("den", second)))
        elif name == "r" and parts:
            found.append(m("rad", m("deg", first), m("e", second)) if len(parts) > 1 else
                         m("rad", m("deg"), m("e", first), degHide="1"))
        elif name == "s" and parts:
            self.shifted(names, parts, found)
        elif name == "i" and parts:
            low, high, over = (parts + [[], [], []])[:3]
            sign = next((sign for switch_name, _, sign in said if switch_name in ("fc", "vc") and sign), None) or (
                "∑" if "su" in names else "∏" if "pr" in names else "∫")
            found.append(m("nary", m("sub", low), m("sup", high), m("e", over), chr=sign, limLoc="subSup" if "in" in names or sign == "∫" else "undOvr"))
        elif name == "b" and parts:
            signs = {switch_name: sign for switch_name, _, sign in said if sign}
            if "bc" in signs:
                left, right = signs["bc"], CLOSING.get(signs["bc"], signs["bc"])
            elif signs:
                left, right = signs.get("lc", ""), signs.get("rc", "")
            else:
                left, right = "(", ")"
            found.append(m("d", m("e", first), begChr=left, endChr=right))
        elif name == "a" and parts:
            columns = next((int(number) for switch_name, number, _ in said if switch_name == "co" and is_number(number)), 1)
            columns = max(1, min(columns, len(parts)))
            if columns == 1:
                found.append(m("eqArr", *(m("e", part) for part in parts)))
            else:
                found.append(m("m", *(m("mr", *(m("e", part) for part in parts[at:at + columns])) for at in range(0, len(parts), columns))))
        elif name == "o" and parts:
            self.over_each_other(parts, found)
        elif name == "l" and parts:
            for n, part in enumerate(parts):
                found += [letters(", ")] * bool(n) + part
        elif name == "x" and parts:
            if names and set(names) <= {"to", "bo"}:
                for side in names:
                    first = [m("bar", m("e", first), pos="top" if side == "to" else "bot")]
                found += first
            else:
                found.append(m("borderBox", m("e", first)))
        elif name != "d":  # \d only moves what follows
            for part in parts:
                found += part

    @staticmethod
    def shifted(names, parts, found):
        """A raised or lowered text; what it belongs to stands before it."""
        base = []
        if found:
            last = found[-1]
            if fb2_math.local(last) == "r":
                text = last[0].text or ""
                word = re.search(r"(?:[^\W\d_]|\d+(?:[.,]\d+)?|[^\s\w])$", text)
                if word:
                    last[0].text = text[:word.start()]
                    if not last[0].text:
                        found.pop()
                    base = [letters(word[0])]
            else:
                base = [found.pop()]
        if len(parts) > 1:
            found.append(m("sSubSup", m("e", base), m("sub", parts[1]), m("sup", parts[0])))
        elif "do" in names:
            if base and fb2_math.local(base[0]) == "sSup":  # x with a power and an index
                power = base[0]
                found.append(m("sSubSup", m("e", list(power[0])), m("sub", parts[0]), m("sup", list(power[1]))))
            else:
                found.append(m("sSub", m("e", base), m("sub", parts[0])))
        elif base and fb2_math.local(base[0]) == "sSub":
            index = base[0]
            found.append(m("sSubSup", m("e", list(index[0])), m("sub", list(index[1])), m("sup", parts[0])))
        else:
            found.append(m("sSup", m("e", base), m("sup", parts[0])))

    @staticmethod
    def over_each_other(parts, found):
        """Signs written over each other: a number in a circle, or a letter with a sign over it."""
        plain = ["".join(text for part in items for text, _ in fb2_math.formula(part)).strip() for items in parts]
        circle = next((n for n, text in enumerate(plain) if text and text in CIRCLES), None)
        if circle is not None and len(plain) == 2:
            word = plain[1 - circle]
            found.append(letters(CIRCLED.get(word, word)))
        elif len(plain) == 2 and len(plain[0]) == 1 and plain[1] in fb2_math.ACCENTS:
            found.append(m("acc", m("e", parts[0]), chr=fb2_math.ACCENTS[plain[1]]))
        elif len(plain) == 2 and plain[1] in ("/", "\\"):  # struck out
            found.append(letters(plain[0] + "\u0338"))
        else:
            for part in parts:
                found += part


def equation(text):
    """The formula of an EQ field as Shown.parts gives it. One without any special part is plain text."""
    items = Equation(text).items()
    if not items:
        return []
    if all(fb2_math.local(item) == "r" for item in items):
        return texts("".join(item[0].text or "" for item in items))
    return [("math", m("oMath", *items))]
