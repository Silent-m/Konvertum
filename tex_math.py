"""Formulas written in TeX between $ signs, as Markdown texts have them, as MathML.

Only what is surely a formula is read as one: "$5 and $10" are prices. A formula with a command that is not known here
stays in the text as it is typed.
"""
import re
from html import escape

import fb2_cancel
from fb2_formula import in_alphabet

MAX_LENGTH = 20_000  # characters of one formula
MAX_DEPTH = 40  # groups inside one another
# $x$ as Pandoc and GitHub read it: no space after the first sign or before the last, and no letter or digit beside them
INLINE = re.compile(r"(?<![\\$\w])\$(?![\s$])((?:\\.|[^\\$\n\ufdd0-\ufdd3\x02]|\n(?![ \t]*\n))+)(?<!\s)\$(?![\w$])")
DISPLAY = re.compile(r"(?<![\\$])\$\$((?:\\.|[^\\$\ufdd0-\ufdd3\x02])+)\$\$(?!\$)", re.S)


class Unable(Exception):
    """This is no formula, or one that cannot be read."""


def table(text):
    found = {}
    for part in text.split():
        names, _, sign = part.rpartition(":")
        found.update(dict.fromkeys(names.split(","), sign))
    return found


LETTERS = table("""alpha:α beta:β gamma:γ delta:δ epsilon:ϵ varepsilon:ε zeta:ζ eta:η theta:θ vartheta:ϑ iota:ι kappa:κ
varkappa:ϰ lambda:λ mu:μ nu:ν xi:ξ omicron:ο pi:π varpi:ϖ rho:ρ varrho:ϱ sigma:σ varsigma:ς tau:τ upsilon:υ phi:ϕ varphi:φ
chi:χ psi:ψ omega:ω digamma:ϝ hbar,hslash:ℏ ell:ℓ imath:ı jmath:ȷ wp:℘ aleph:ℵ beth:ℶ gimel:ℷ partial:∂ eth:ð""")
UPRIGHT = table("""Gamma:Γ Delta:Δ Theta:Θ Lambda:Λ Xi:Ξ Pi:Π Sigma:Σ Upsilon:Υ Phi:Φ Psi:Ψ Omega:Ω infty:∞ nabla:∇
emptyset,varnothing:∅ Re:ℜ Im:ℑ angle:∠ measuredangle:∡ triangle,vartriangle:△ square,Box:□ blacksquare:■ diamondsuit:♢ heartsuit:♡ spadesuit:♠
clubsuit:♣ top:⊤ bot:⊥ degree:° mho:℧ AA:Å complement:∁ prime:′ dag:† ddag:‡ S:§ P:¶ pounds:£ euro:€ copyright:© checkmark:✓
flat:♭ natural:♮ sharp:♯ Diamond:◇ lozenge:◊ bigstar:★ N:ℕ R:ℝ Z:ℤ""")
del UPRIGHT["N"], UPRIGHT["R"], UPRIGHT["Z"]
SIGNS = table("""pm:± mp:∓ times:× div:÷ cdot:⋅ centerdot:⋅ ast:* star:⋆ circ:∘ bullet:∙ oplus:⊕ ominus:⊖ otimes:⊗ oslash:⊘
odot:⊙ dagger:† ddagger:‡ amalg:⨿ cap:∩ cup:∪ uplus:⊎ sqcap:⊓ sqcup:⊔ vee,lor:∨ wedge,land:∧ setminus,smallsetminus:∖ wr:≀ diamond:⋄
bigcirc:◯ ltimes:⋉ rtimes:⋊ triangleleft:◁ triangleright:▷ le,leq:≤ leqslant:⩽ ge,geq:≥ geqslant:⩾ ne,neq:≠ equiv:≡ sim:∼ simeq:≃ approx:≈
cong:≅ propto,varpropto:∝ ll:≪ gg:≫ lll:⋘ ggg:⋙ doteq:≐ asymp:≍ prec:≺ succ:≻ preceq:⪯ succeq:⪰ lesssim:≲ gtrsim:≳ lessgtr:≶ gtrless:≷
approxeq:≊ triangleq:≜ coloneqq,coloneq:≔ eqqcolon:≕ in:∈ notin:∉ ni:∋ subset:⊂ supset:⊃ subseteq:⊆ supseteq:⊇ subsetneq:⊊ supsetneq:⊋
nsubseteq:⊈ sqsubseteq:⊑ sqsupseteq:⊒ mid:∣ nmid:∤ parallel:∥ nparallel:∦ perp:⊥ vdash:⊢ dashv:⊣ models,vDash:⊨ Vdash:⊩ bowtie:⋈ smile:⌣ frown:⌢
forall:∀ exists:∃ nexists:∄ neg,lnot:¬ therefore:∴ because:∵ to,rightarrow:→ gets,leftarrow:← leftrightarrow:↔ Rightarrow:⇒
Leftarrow:⇐ Leftrightarrow:⇔ implies,Longrightarrow:⟹ impliedby,Longleftarrow:⟸ iff,Longleftrightarrow:⟺ longrightarrow:⟶ longleftarrow:⟵
longleftrightarrow:⟷ mapsto:↦ longmapsto:⟼ uparrow:↑ downarrow:↓ updownarrow:↕ Uparrow:⇑ Downarrow:⇓ nearrow:↗ searrow:↘ swarrow:↙ nwarrow:↖
hookrightarrow:↪ hookleftarrow:↩ rightharpoonup:⇀ rightharpoondown:⇁ leftharpoonup:↼ leftharpoondown:↽ rightleftharpoons:⇌ leftrightharpoons:⇋
leadsto,rightsquigarrow:⇝ twoheadrightarrow:↠ nrightarrow:↛ nleftarrow:↚ ldots,dots,dotsc,dotso:… cdots,dotsb,dotsm,dotsi:⋯ vdots:⋮ ddots:⋱
surd:√ lt:< gt:> And:& backslash:\\ lbrace:{ rbrace:} lbrack:[ rbrack:] langle:⟨ rangle:⟩ lfloor:⌊ rfloor:⌋ lceil:⌈ rceil:⌉ vert,lvert,rvert:|
Vert,lVert,rVert:‖""")
SIGNS["colon"] = ":"
BIG = table("""sum:∑ prod:∏ coprod:∐ bigcup:⋃ bigcap:⋂ bigvee:⋁ bigwedge:⋀ bigoplus:⨁ bigotimes:⨂ bigodot:⨀ biguplus:⨄ bigsqcup:⨆""")
INTEGRALS = table("int:∫ iint:∬ iiint:∭ oint:∮ oiint:∯ smallint:∫")
NAMES = set("arccos arcsin arctan arg cos cosh cot coth csc deg dim exp hom ker lg ln log sec sin sinh tan tanh sgn tg ctg arctg".split())
LIMITS = {**{name: name for name in "det gcd inf lim max min sup Pr".split()}, "limsup": "lim sup", "liminf": "lim inf",
          "argmax": "arg max", "argmin": "arg min"}
ACCENTS = table("""hat,widehat:^ tilde,widetilde:~ bar:¯ vec,overrightarrow:→ dot:˙ ddot:¨ check,widecheck:ˇ acute:´ grave:` breve:˘
overline:‾ overleftarrow:←""")
ALPHABETS = {"mathbb": "double-struck", "mathcal": "script", "mathscr": "script", "mathfrak": "fraktur"}
VARIANTS = {"mathrm": "normal", "mathbf": "bold", "boldsymbol": "bold-italic", "bm": "bold-italic", "mathit": "italic", "mathsf": "normal",
            "mathtt": "normal", "rm": "normal", "bf": "bold"}
WORDS = {"text", "mbox", "textrm", "textnormal", "textsf", "texttt", "textup", "hbox", "textit", "textbf"}
SPACES = {",": 0.167, ":": 0.222, ">": 0.222, ";": 0.278, "!": 0, " ": 0.333, "quad": 1, "qquad": 2, "thinspace": 0.167, "medspace": 0.222,
          "thickspace": 0.278, "enspace": 0.5, "negthinspace": 0, "\n": 0.333}
IGNORED = {"displaystyle", "textstyle", "scriptstyle", "scriptscriptstyle", "limits", "nolimits", "nonumber", "notag", "hline", "allowbreak",
           "strut", "mathstrut", "/", "-"}
SIZES = re.compile(r"[Bb]igg?[lrm]?")
NEGATED = {"=": "≠", "∈": "∉", "∋": "∌", "⊂": "⊄", "⊃": "⊅", "⊆": "⊈", "⊇": "⊉", "≡": "≢", "∼": "≁", "≈": "≉", "≅": "≇", "<": "≮", ">": "≯",
           "≤": "≰", "≥": "≱", "∃": "∄", "∣": "∤", "∥": "∦"}
BRACKETS = {"matrix": ("", ""), "smallmatrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"), "vmatrix": ("|", "|"),
            "Vmatrix": ("‖", "‖"), "cases": ("{", ""), "array": ("", "")}
LINED = {"aligned", "align", "split", "alignat", "alignedat", "eqnarray", "flalign"}  # equations that stand in line at their &
ROWS = {"gathered", "gather", "multline", "equation", "displaymath", "math"}
TOKEN = re.compile(r"\\(?:(?:operatorname|tag)\*|[a-zA-Z]+|.)|[0-9]+(?:\.[0-9]+)?|.", re.S)


def sign(text, **looks):
    return "<mo" + "".join(f' {name}="{value}"' for name, value in looks.items()) + f">{escape(text)}</mo>"


def name(text, variant=""):
    return "<mi" + (f' mathvariant="{variant}"' if variant else "") + f">{escape(text)}</mi>"


def one(items):
    """items as one element."""
    return items[0] if len(items) == 1 else f"<mrow>{''.join(items)}</mrow>"


class Reader:
    def __init__(self, text):
        self.text, self.at, self.depth = text, 0, 0
        self.variant = ""  # of the letters being read, such as "bold"
        self.tag = ""  # the number of the equation

    def skip(self):
        while self.at < len(self.text) and self.text[self.at] in " \t\n\r~":
            self.at += 1

    def peek(self):
        self.skip()
        m = TOKEN.match(self.text, self.at)
        return m.group() if m else ""

    def next(self):
        token = self.peek()
        self.at += len(token)
        return token

    def expect(self, wanted):
        if self.next() != wanted:
            raise Unable

    def raw(self):
        """The text of a group as it is typed."""
        self.skip()
        if self.text[self.at:self.at + 1] != "{":
            raise Unable
        depth, start = 0, self.at + 1
        while self.at < len(self.text):
            char = self.text[self.at]
            self.at += 2 if char == "\\" else 1
            depth += (char == "{") - (char == "}")
            if not depth:
                return self.text[start:self.at - 1]
        raise Unable

    def words(self):
        text = re.sub(r"\\([ %&#_{}])", r"\1", self.raw()).replace("~", " ")
        if re.search(r"[\\{}]", text):
            raise Unable
        return " ".join(text.replace("\n", " ").split(" "))

    def option(self):
        """What stands in square brackets here, or None."""
        if self.peek() != "[":
            return None
        end = self.text.find("]", self.at)
        if end < 0:
            raise Unable
        found, self.at = self.text[self.at + 1:end], end + 1
        return found

    def argument(self, variant=None):
        """What a command is about: a group or one sign."""
        token = self.peek()
        if not token or token in ("}", "&", "^", "_", "\\\\", "\\right", "\\end"):
            raise Unable
        before = self.variant
        self.variant = before if variant is None else variant
        self.depth += 1
        if self.depth > MAX_DEPTH:
            raise Unable
        if token == "{":
            self.next()
            made = one(self.row({"}"}))
            self.expect("}")
        else:
            if token[0].isdigit():  # \frac12 is a half
                token = token[0]
            self.at += len(token)
            made = one(self.item(token))
        self.depth -= 1
        self.variant = before
        return made

    def row(self, stops):
        """The elements up to one of the signs stops, which is left to be read."""
        items = []
        limits = False  # what is written below and above the last one stands under and over it
        before = self.variant  # "\\bf" counts up to the end of the group
        while True:
            fb2_cancel.check()
            token = self.peek()
            if token in stops or not token:
                if not token and "" not in stops:
                    raise Unable
                self.variant = before
                return items
            if token in ("}", "&", "\\\\", "\\right", "\\end"):
                raise Unable
            if token in ("^", "_", "'"):
                self.scripts(items, limits)
                limits = False
                continue
            self.next()
            if token == "\\limits":
                limits = True
                continue
            if token == "\\nolimits":
                limits = False
                continue
            command = token[1:] if token[0] == "\\" else ""
            if command == "middle":
                items.append(sign(self.bracket(), stretchy="true"))
                continue
            items += self.item(token)
            limits = command in BIG or command in LIMITS or command in ("underbrace", "overbrace") or token == "\\operatorname*"

    def scripts(self, items, limits):
        low = high = None
        primes = 0
        while True:
            token = self.peek()
            if token == "'":
                self.next()
                primes += 1
            elif token == "^" and high is None:
                self.next()
                high = self.argument()
            elif token == "_" and low is None:
                self.next()
                low = self.argument()
            elif token in ("^", "_"):
                raise Unable
            else:
                break
        base = items.pop() if items else "<mrow></mrow>"
        if primes:
            mark = sign("′" * primes)
            high = mark if high is None else f"<mrow>{mark}{high}</mrow>"
        under, over, both = ("munder", "mover", "munderover") if limits else ("msub", "msup", "msubsup")
        if low is None:
            items.append(f"<{over}>{base}{high}</{over}>")
        elif high is None:
            items.append(f"<{under}>{base}{low}</{under}>")
        else:
            items.append(f"<{both}>{base}{low}{high}</{both}>")

    def bracket(self):
        """The sign after \\left, \\right and the like; "" for a full stop."""
        token = self.next()
        if token in ("", "{", "}", "$"):
            raise Unable
        if token in ("\\{", "\\}", "\\|"):
            return {"{": "{", "}": "}", "|": "‖"}[token[1]]
        if token[0] == "\\":
            if token[1:] not in SIGNS:
                raise Unable
            return SIGNS[token[1:]]
        return "" if token == "." else {"<": "⟨", ">": "⟩"}.get(token, token[0])

    def item(self, token):
        """The elements for one sign or command, with what belongs to it."""
        variant = self.variant
        if token[0].isdigit():
            return [f'<mn{f""" mathvariant="{variant}" """.rstrip() if variant.startswith("bold") else ""}>{token}</mn>']
        if token == "{":
            self.at -= 1
            return [self.argument()]
        if token[0] != "\\":
            if token.isalpha():
                return [name(token, variant)]
            if token in "#$%" or ord(token) < 32:
                raise Unable
            return [sign({"-": "−", "`": "‘"}.get(token, token))]
        token = token[1:]
        if token in ("{", "}", "|"):
            return [sign("‖" if token == "|" else token)]
        if token in ("%", "#", "$", "_", "&"):
            return [sign(token)]
        if token in SPACES:
            return [f'<mspace width="{SPACES[token]}em"/>'] if SPACES[token] else []
        if token in LETTERS:
            return [name(LETTERS[token], variant if variant.startswith("bold") else "")]
        if token in UPRIGHT:
            return [name(UPRIGHT[token], "bold" if variant.startswith("bold") else "normal")]
        if token in SIGNS:
            return [sign(SIGNS[token])]
        if token in BIG:
            return [sign(BIG[token])]
        if token in INTEGRALS:
            return [sign(INTEGRALS[token])]
        if token in LIMITS:
            return [sign(LIMITS[token], movablelimits="true")]
        if token in NAMES:
            return [name(token)]
        if token in IGNORED or SIZES.fullmatch(token):
            return []
        return self.command(token)

    def command(self, token):
        if token in ("frac", "dfrac", "tfrac", "cfrac"):
            return [f"<mfrac>{self.argument()}{self.argument()}</mfrac>"]
        if token in ("binom", "dbinom", "tbinom"):
            return [f'<mrow>{sign("(")}<mfrac linethickness="0">{self.argument()}{self.argument()}</mfrac>{sign(")")}</mrow>']
        if token == "sqrt":
            degree = self.option()
            under = self.argument()
            if degree is None:
                return [f"<msqrt>{under}</msqrt>"]
            return [f"<mroot>{under}{self.part(degree)}</mroot>"]
        if token in WORDS:
            text = self.words()
            return [f"<mtext>{escape(text.replace(' ', chr(160)))}</mtext>"] if text else []
        if token in ("operatorname", "operatorname*"):
            text = re.sub(r"\\[,;: !]", " ", self.raw())
            if not re.fullmatch(r"[\w .-]+", text):
                raise Unable
            return [sign(" ".join(text.split()), movablelimits="true") if token[-1] == "*" else name(" ".join(text.split()))]
        if token in ("mathrm", "mathsf", "mathtt", "mathbf", "mathit") and re.match(r"\s*\{\w{2,}\}", self.text[self.at:self.at + 200]):
            return [name(self.raw(), VARIANTS[token])]
        if token in ("rm", "bf"):
            self.variant = VARIANTS[token]
            return []
        if token in VARIANTS:
            return [self.argument(VARIANTS[token])]
        if token in ALPHABETS:
            text = self.raw() if self.peek() == "{" else self.next()
            if not re.fullmatch(r"[A-Za-z0-9 ]+", text):
                raise Unable
            return [name(in_alphabet(char, ALPHABETS[token])) for char in text if char != " "]
        if token in ACCENTS:
            return [f'<mover accent="true">{self.argument()}{sign(ACCENTS[token])}</mover>']
        if token == "underline":
            return [f'<munder>{self.argument()}{sign("_")}</munder>']
        if token == "overbrace":
            return [f'<mover>{self.argument()}{sign("⏞")}</mover>']
        if token == "underbrace":
            return [f'<munder>{self.argument()}{sign("⏟")}</munder>']
        if token in ("overset", "stackrel"):
            above, base = self.argument(), self.argument()
            return [f"<mover>{base}{above}</mover>"]
        if token == "underset":
            below, base = self.argument(), self.argument()
            return [f"<munder>{base}{below}</munder>"]
        if token in ("xrightarrow", "xleftarrow"):
            below = self.option()
            arrow, above = sign("→" if token == "xrightarrow" else "←", stretchy="true"), self.argument()
            if below is None:
                return [f"<mover>{arrow}{above}</mover>"]
            return [f"<munderover>{arrow}{self.part(below)}{above}</munderover>"]
        if token == "not":
            found = self.item(self.next() or "}")
            plain = re.fullmatch("<mo>(.+)</mo>", found[0]) if len(found) == 1 else None
            signs = {escape(key): value for key, value in NEGATED.items()}
            if not plain or plain[1] not in signs:
                raise Unable
            return [sign(signs[plain[1]])]
        if token in ("pmod", "bmod", "mod"):
            if token == "bmod":
                return ['<mspace width="0.222em"/>', sign("mod"), '<mspace width="0.222em"/>']
            inner = name("mod") + '<mspace width="0.333em"/>' + self.argument()
            return ['<mspace width="1em"/>', f"<mrow>{sign('(')}{inner}{sign(')')}</mrow>" if token == "pmod" else f"<mrow>{inner}</mrow>"]
        if token == "left":
            first = self.bracket()
            self.depth += 1
            if self.depth > MAX_DEPTH:
                raise Unable
            inner = self.row({"\\right"})
            self.next()
            self.depth -= 1
            return [self.between(first, "".join(inner), self.bracket())]
        if token == "substack":
            self.expect("{")
            rows = self.lines("}")
            self.expect("}")
            return [self.rows_of(rows)]
        if token == "begin":
            return self.environment()
        if token in ("tag", "tag*"):
            text = self.words()
            self.tag = text if token[-1] == "*" else f"({text})"
            return []
        if token == "label":
            self.raw()
            return []
        raise Unable

    @staticmethod
    def between(first, inner, last):
        return "<mrow>" + (sign(first, fence="true", stretchy="true") if first else "") + inner + \
            (sign(last, fence="true", stretchy="true") if last else "") + "</mrow>"

    def part(self, text):
        """A formula inside this one."""
        inner = Reader(text)
        inner.depth = self.depth + 1
        if inner.depth > MAX_DEPTH:
            raise Unable
        return one(inner.row({""}))

    def lines(self, end):
        rows = [[]]
        while True:
            rows[-1].append("".join(self.row({"&", "\\\\", "\\cr", end})))
            token = self.peek()
            if token == end:
                break
            self.next()
            if token != "&":
                if self.peek() == "[" and re.match(r"\[\s*-?[\d.]+\s*(?:pt|em|ex|mm|cm)\s*\]", self.text[self.at:self.at + 40]):
                    self.option()
                rows.append([])
        if not any(rows[-1]):
            rows.pop()
        return rows

    @staticmethod
    def rows_of(rows, sides=""):
        return "<mtable" + (f' columnalign="{sides}"' if sides else "") + ">" + "".join(
            "<mtr>" + "".join(f"<mtd>{cell}</mtd>" for cell in row) + "</mtr>" for row in rows) + "</mtable>"

    def environment(self):
        kind = self.raw()
        plain = kind.rstrip("*")
        if plain not in BRACKETS and plain not in LINED and plain not in ROWS:
            raise Unable
        self.depth += 1
        if self.depth > MAX_DEPTH:
            raise Unable
        sides = ""
        if plain == "array":
            self.option()
            sides = " ".join({"l": "left", "c": "center", "r": "right"}.get(char, "?") for char in re.sub(r"[\s|]", "", self.raw()))
            if "?" in sides:
                raise Unable
        elif plain in ("alignat", "alignedat"):
            self.raw()
        elif plain in ("aligned", "gathered", "split"):
            self.option()
        rows = self.lines("\\end")
        self.next()
        if self.raw() != kind or not rows:
            raise Unable
        self.depth -= 1
        if plain in ROWS or plain in LINED:
            if len(rows) == 1:
                return ["".join(rows[0])]
        if plain in LINED:
            sides = " ".join(("right", "left")[n % 2] for n in range(max(map(len, rows))))
        if plain == "cases":
            sides = "left left"
        made = self.rows_of(rows, sides)
        first, last = BRACKETS.get(plain, ("", ""))
        return [self.between(first, made, last)] if first or last else [made]


def mathml(text, display=False):
    """The formula as MathML, a text; raises Unable."""
    if len(text) > MAX_LENGTH or not text.strip():
        raise Unable
    reader = Reader(text)
    made = "".join(reader.row({""}))
    if "<m" not in made or not re.search(r">[^<]", made):
        raise Unable
    if reader.tag:
        made += f'<mspace width="2em"/><mtext>{escape(reader.tag)}</mtext>'
    return '<math display="block">' + made + "</math>" if display else f"<math>{made}</math>"


def is_text(text):
    """True if what stands between two $ signs is ordinary text, such as "5 (US" in "$5 (US$)"."""
    bare = re.sub(r"\\(?:text\w*|mbox|operatorname\*?|mathrm)\s*\{[^{}]*\}|\\[a-zA-Z]+", " \\\\ ", text)
    words = re.findall(r"[^\W\d_]{2,}", bare)
    if not words:
        return False
    if re.search(r"[^\W\d_]{2,}[,;:.]?\s+[^\W\d_]{2,}", bare):
        return True
    if re.search(r"[\\^_=<>+]", bare):
        return False
    return bool(re.search(r"\s", bare.strip())) or max(map(len, words)) > 3 or bare.count("(") != bare.count(")")


def inline(text):
    """The MathML of the formula between two $ signs, or None if it stays as it is typed."""
    try:
        return None if is_text(text) else mathml(text)
    except Unable:
        return None


def block(text):
    """The MathML of the formula between $$ and $$, or None."""
    try:
        return mathml(text, display=True)
    except Unable:
        return None
