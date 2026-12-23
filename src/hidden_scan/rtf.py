"""Rich text files (.rtf).

Works the way Word reads them: a style number alone does not change how text looks, and whatever a program does
not know is skipped. The latter makes it easy to put text into a file that nobody gets to see.
"""
from __future__ import annotations

import codecs
import re
import unicodedata
from collections import Counter
from copy import copy
from dataclasses import dataclass, field

from . import colour, docx
from .report import Report

TOKEN = re.compile(rb"\\([a-zA-Z]{1,32})(-?\d{1,10})? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z])|([{}])|[\r\n\0]+|([^\\{}\r\n\0]+)|\\", re.DOTALL)
CODE_PAGES = {77: "mac_roman", 128: "cp932", 129: "cp949", 130: "johab", 134: "gbk", 136: "cp950", 161: "cp1253", 162: "cp1254", 163: "cp1258",
              177: "cp1255", 178: "cp1256", 186: "cp1257", 204: "cp1251", 222: "cp874", 238: "cp1250", 255: "cp437"}
SYMBOLS = {"line": "\n", "softline": "\n", "tab": "\t", "emdash": "\u2014", "endash": "\u2013", "emspace": " ", "enspace": " ",
           "qmspace": " ", "bullet": "\u2022", "lquote": "\u2018", "rquote": "\u2019", "ldblquote": "\u201c", "rdblquote": "\u201d",
           "zwj": "\u200d", "zwnj": "\u200c", "zwbo": "\u200b", "zwnbo": "\u2060", "ltrmark": "\u200e", "rtlmark": "\u200f"}
ENDS = {"par", "sect", "page", "column", "cell", "nestcell", "row", "nestrow"}
HEADERS = {"header": "header", "headerl": "header", "headerr": "header", "headerf": "header", "footer": "footer", "footerl": "footer",
           "footerr": "footer", "footerf": "footer", "footnote": "footnotes"}
LIMITS = {"title": 150, "author": 80, "operator": 80, "subject": 80, "keywords": 80, "comment": 80, "doccomm": 80, "category": 80,
          "manager": 80, "company": 80, "hlinkbase": 80, "generator": 200}
# Parts that hold numbers, names or data of the program and show nothing
# Parts that Word does not show, and what they hold: "data" is written as hexadecimal numbers, "names" are separated by semicolons
DATA = {"pict", "objdata", "datastore", "datafield", "svb", "themedata", "colorschememapping", "blipuid", "panose", "fontemb", "passwordhash", "password",
        "objclass", "objtime", "atrfstart", "atrfend", "atnref", "atntime", "atndate", "atnid", "atnicn", "atnparent", "wgrffmtfilter"}
NAMES = {"fonttbl", "colortbl", "stylesheet", "listtable", "listoverridetable", "liststylename", "revtbl", "rsidtbl", "filetbl", "latentstyles", "xmlnstbl",
         "falt", "mmathPr", "bliptag", "objname", "objalias", "objsect", "bkmkstart", "bkmkend", "pnseclvl", "pn",
         "defchp", "defpap", "ftnsep", "ftnsepc", "ftncn", "aftnsep", "aftnsepc", "aftncn", "fchars", "lchars", "nesttableprops", "sp",
         "picprop", "info", "userprops", "ffname", "ffformat", "ffentrymcr", "ffexitmcr", "ffl", "formfield", "keycode", "pgptbl",
         "background", "hl", "hlloc", "hlsrc", "hlfr", "xform", "xmlopen", "xmlattrname", "xmlattrvalue", "factoidname", "protusertbl"}
FOR_OLD_PROGRAMS = {"nonshppict", "shprslt"}             # the same once more, for programs that do not know the new way
OTHERS = {*FOR_OLD_PROGRAMS, "sn", "sv", "propname", "staticval", "docvar", "ffdeftext", "ffhelptext", "ffstattext", "atnauthor", "template", "annotation",
          "fldinst", "listtext", "pntext"}
IN_FRONT_OF_A_STAR = {"cs", "ds", "ts", "shpinst", "shptxt", "shppict", "do", "ud"}      # marked as optional, but Word knows them
FAR_TWIPS = 55 * 567          # as for Word: 55 cm
MAX_DEPTH = 5000


@dataclass
class State:
    """What a group takes over from the one around it."""
    kind: str = ""                     # the part this belongs to if it is not shown
    part: str = "body"
    box: Box | None = None
    names: dict[str, str] | None = None                  # the properties of the object this belongs to
    index: bool = False                # an entry for an index or a table of contents
    colour: int | None = None
    highlight: int = 0
    back: int = 0                      # \\cb, which Word ignores
    pattern: tuple[int, int, int] = (0, 0, 0)            # behind the letters: fill, colour of the pattern, its strength
    size: float = 12
    scale: int = 100
    hidden: bool = False
    deleted: bool = False
    inserted: bool = False
    font: int | None = None
    skip: int = 1                      # \\uc: characters that stand in for one that old programs do not know
    paragraph: tuple[int, int, int] = (0, 0, 0)
    in_table: bool = False
    level: int = 1                     # tables inside tables
    frame: int = 0

    def plain(self) -> None:
        self.colour, self.highlight, self.back, self.pattern, self.size, self.scale, self.font = None, 0, 0, (0, 0, 0), 12, 100, None
        self.hidden = self.deleted = self.inserted = False


@dataclass(eq=False)
class Box:
    """A drawn object."""
    left: int = 0
    top: int = 0
    names: dict[str, str] = field(default_factory=dict)

    def fill(self) -> colour.RGB | None:
        if self.names.get("fFilled") == "0" or self.names.get("fillType", "0") != "0":
            return None
        value = self.names.get("fillColor", "")          # a number with blue in the highest place
        return (int(value) & 255, int(value) >> 8 & 255, int(value) >> 16 & 255) if re.fullmatch(r"[0-9]{1,8}", value) else None


@dataclass(eq=False)
class Row:
    fills: list[tuple[int, int, int]] = field(default_factory=list)


@dataclass(eq=False)
class Paragraph:
    part: str
    box: Box | None
    runs: list[tuple[list[str], State]] = field(default_factory=list)
    fill: tuple[int, int, int] = (0, 0, 0)
    frame: int = 0
    cells: list[tuple[Row, int]] = field(default_factory=list)      # the innermost first


class Document:
    def __init__(self, data: bytes, report: Report):
        self.data, self.report = data, report
        self.encoding, self.default_font = "cp1252", None
        self.fonts: dict[int | None, str] = {}
        self.colours: list[colour.RGB | None] = []
        self.paragraphs: list[Paragraph] = []
        self.open: dict[tuple[str, Box | None], Paragraph] = {}
        self.boxes: list[Box] = []
        self.background: Box | None = None
        self.objects: list[dict[str, str]] = []           # the properties of drawn objects and pictures
        self.rows: dict[int, Row] = {}
        self.cells: dict[int, int] = {}
        self.pending = (0, 0, 0)                          # the background of the next cell
        self.counts: Counter[str] = Counter()
        self.comments: list[tuple[str, str]] = []
        self.author = ""
        self.properties: list[list[str]] = []
        self.unseen: list[tuple[str, str]] = []           # the texts of parts that are not shown, and their names
        self.substitutes: list[str] = []
        self.end = self.read()

    # ---------------------------------------------------------------- Reading

    def read(self) -> int:
        """Goes through the file and returns where the document ends."""
        data, place, state = self.data, 0, State()
        stack: list[tuple[State, list[str]]] = []         # what applies outside of each open group
        texts: list[str] = []                             # collects the text of a part that is not shown
        fresh = starred = False                           # directly behind { and behind \\*
        raw, raw_font = bytearray(), None                 # bytes that may only make up a character together
        swallow, character, half = 0, "", 0               # what is left to skip behind a \\u, its character, half of a pair

        def flush() -> None:
            if raw:
                self.put(raw.decode(self.codec(raw_font), "replace"), state, texts)
                raw.clear()

        while place < len(data) and (m := TOKEN.match(data, place)):
            place = m.end()
            word, number, code, symbol, brace, plain = m.groups()
            if code or plain:
                piece = bytes([int(code, 16)]) if code else plain
                if swallow:
                    self.substitute(character, piece[:swallow], state)
                    swallow, piece = max(0, swallow - len(piece)), piece[swallow:]
                if piece:
                    if state.font != raw_font:
                        flush()
                        raw_font = state.font
                    raw += piece
                fresh = False
                continue
            if not (word or symbol or brace):             # line breaks mean nothing
                continue
            flush()
            if brace == b"{":
                if len(stack) >= MAX_DEPTH:
                    raise ValueError("too many groups inside each other")
                stack.append((state, texts))
                state, fresh, starred, swallow = copy(state), True, False, 0
            elif brace:
                if not stack:
                    return m.start()
                state, texts = self.leave(state, texts, stack)
                fresh, swallow = False, 0
                if not stack:
                    return place
            elif symbol:
                if symbol == b"*":
                    starred = True
                    continue
                fresh = False
                if swallow:
                    swallow -= 1
                elif symbol in (b"\\", b"{", b"}"):
                    self.put(symbol.decode(), state, texts)
                elif symbol in (b"~", b"_"):
                    self.put("\u00a0" if symbol == b"~" else "-", state, texts)
                elif symbol in (b"\n", b"\r"):
                    self.control("par", None, state, texts)
            else:
                name, value = word.decode(), int(number) if number else None
                if name == "bin":
                    skipped, place = data[place:place + max(0, value or 0)], place + max(0, value or 0)
                    if state.kind not in DATA:
                        self.unseen.append(("bin", skipped.decode("latin-1")))
                elif name == "u":
                    unit = (value or 0) & 0xFFFF
                    if 0xDC00 <= unit < 0xE000 and half:
                        character = chr(0x10000 + ((half - 0xD800) << 10) + unit - 0xDC00)
                    else:
                        character = chr(unit)
                    half = unit if 0xD800 <= unit < 0xDC00 else 0
                    if not half:
                        self.put(character if not 0xDC00 <= ord(character) < 0xE000 else "\ufffd", state, texts)
                    swallow = max(0, min(state.skip, 1_000_000))
                elif swallow and not fresh:
                    swallow -= 1
                elif (fresh or starred) and self.enter(name, starred, state):
                    texts = []
                else:
                    self.control(name, value, state, texts)
                fresh = starred = False
        flush()
        while stack:                                      # the file is cut off
            state, texts = self.leave(state, texts, stack)
        return len(data)

    def codec(self, font: int | None) -> str:
        return self.fonts.get(self.default_font if font is None else font, self.encoding)

    def enter(self, name: str, starred: bool, state: State) -> bool:
        """A group that is something special begins. True if its text is not shown."""
        if name in HEADERS:
            state.part, state.box = HEADERS[name], None
            state.plain()
        elif name in ("shp", "do"):
            state.box = Box()
            state.names = state.box.names
            self.boxes.append(state.box)
            self.objects.append(state.names)
            if state.kind == "background":
                self.background = state.box
        elif name in ("xe", "tc", "tcn"):
            state.index = True
        if name in DATA or name in NAMES or name in OTHERS or name in LIMITS or starred and name not in IN_FRONT_OF_A_STAR:
            if name in ("pict", "objdata") and state.kind not in FOR_OLD_PROGRAMS:
                self.counts[name] += 1
            elif name == "picprop":
                state.names = {}
                self.objects.append(state.names)
            state.kind = name
            return True
        return False

    def leave(self, state: State, texts: list[str], stack: list[tuple[State, list[str]]]) -> tuple[State, list[str]]:
        """A group ends."""
        outside, texts_outside = stack.pop()
        if (state.part, state.box) != (outside.part, outside.box):
            self.end_paragraph(state)
        if texts is not texts_outside:
            text = "".join(texts).strip()
            if state.kind == "colortbl":
                for entry in text.split(";")[:-1]:
                    values = {name: int(value) for name, value in re.findall(r"([rgb])([0-9]+),", entry)}
                    self.colours.append((values.get("r", 0), values.get("g", 0), values.get("b", 0)) if values else None)
            elif state.kind == "sn" and state.names is not None:
                state.names[""] = text                    # the name of the value that follows
            elif state.kind == "sv" and state.names is not None:
                state.names[state.names.get("", "")] = text
            elif state.kind == "atnauthor":
                self.author = text
            elif state.kind == "annotation":
                self.comments.append((text, self.author))
                self.author = ""
            elif state.kind == "propname":
                self.properties.append([text, ""])
            elif state.kind == "staticval" and self.properties:
                self.properties[-1][1] = text
            elif text:
                self.unseen.append((state.kind, text))
        return outside, texts_outside

    def put(self, text: str, state: State, texts: list[str]) -> None:
        if state.kind:
            texts.append(text)
            return
        p = self.open.get((state.part, state.box))
        if p is None:
            p = self.open[state.part, state.box] = Paragraph(state.part, state.box)
            self.paragraphs.append(p)
        if p.runs and p.runs[-1][1] == state:
            p.runs[-1][0].append(text)
            return
        p.runs.append(([text], copy(state)))
        p.fill, p.frame = state.paragraph, state.frame
        if state.in_table and not p.cells:
            p.cells = [(self.rows.setdefault(n, Row()), self.cells.get(n, 0)) for n in range(min(state.level, 50), 0, -1)]

    def substitute(self, character: str, skipped: bytes, state: State) -> None:
        """Characters for old programs. They should look like the one they stand for."""
        text = skipped.decode(self.codec(state.font), "ignore")
        if any(c.isalpha() for c in text) and text not in unicodedata.normalize("NFKD", character) and text != character:
            self.substitutes.append(text)

    def end_paragraph(self, state: State) -> None:
        if (p := self.open.pop((state.part, state.box), None)) is not None:
            p.fill, p.frame = state.paragraph, state.frame

    def control(self, name: str, value: int | None, state: State, texts: list[str]) -> None:
        number = value or 0
        level = max(1, min(state.level, 50)) if name.startswith("nest") or state.kind == "nesttableprops" else 1      # of the table
        if name == "field" and state.kind:
            texts.append(" ")
        elif name in SYMBOLS:
            self.put(SYMBOLS[name], state, texts)
        elif name in ENDS:
            if state.kind:
                texts.append("\n")
            else:
                self.end_paragraph(state)
            if name in ("cell", "nestcell"):
                self.cells[level] = self.cells.get(level, 0) + 1
            elif name in ("row", "nestrow"):
                self.rows[level], self.cells[level] = Row(list(self.rows.get(level, Row()).fills)), 0
        elif name == "plain":
            state.plain()
        elif name == "pard":
            state.paragraph, state.in_table, state.level, state.frame = (0, 0, 0), False, 1, 0
        elif name == "cf":
            state.colour = number
        elif name == "highlight":
            state.highlight = number
        elif name == "cb":
            state.back = number
        elif name in ("chcbpat", "chcfpat", "chshdng"):
            state.pattern = _changed(state.pattern, ("chcbpat", "chcfpat", "chshdng").index(name), number)
        elif name in ("cbpat", "cfpat", "shading"):
            state.paragraph = _changed(state.paragraph, ("cbpat", "cfpat", "shading").index(name), number)
        elif name in ("clcbpat", "clcfpat", "clshdng"):
            self.pending = _changed(self.pending, ("clcbpat", "clcfpat", "clshdng").index(name), number)
        elif name == "trowd":             # may stand in front of the cells and behind them
            self.rows.setdefault(level, Row()).fills.clear()
            self.pending = (0, 0, 0)
        elif name == "cellx":
            self.rows.setdefault(level, Row()).fills.append(self.pending)
            self.pending = (0, 0, 0)
        elif name == "intbl":
            state.in_table = True
        elif name == "itap":
            state.level, state.in_table = number, number > 0
        elif name == "fs":
            state.size = (24 if value is None else value) / 2
        elif name == "charscalex":
            state.scale = 100 if value is None else value
        elif name == "v":
            state.hidden = value != 0
        elif name == "deleted":
            state.deleted = value != 0
        elif name == "revised":
            state.inserted = value != 0
        elif name == "f":
            state.font = value
        elif name == "deff":
            self.default_font = value
        elif name == "uc":
            state.skip = number
        elif name == "ansicpg":
            self.encoding = _codec(f"cp{number}") or self.encoding
        elif name in ("mac", "pc", "pca"):
            self.encoding = {"mac": "mac_roman", "pc": "cp437", "pca": "cp850"}[name]
        elif name == "fcharset" and state.kind == "fonttbl" and (codec := CODE_PAGES.get(number)):
            self.fonts[state.font] = codec
        elif name in ("red", "green", "blue") and state.kind == "colortbl":
            texts.append(f"{name[0]}{number % 256},")
        elif name in ("posx", "posnegx"):
            state.frame = number
        elif name in ("shpleft", "dpx") and state.box:
            state.box.left = number
        elif name in ("shptop", "dpy") and state.box:
            state.box.top = number
        elif name in ("objlink", "objautlink", "objsub"):
            self.counts["link"] += 1

    # ---------------------------------------------------------------- Judging

    def colour(self, number: int | None) -> colour.RGB | None:
        """None is the automatic colour, which adapts to the background."""
        return self.colours[number] if number is not None and 0 <= number < len(self.colours) else None

    def fill(self, pattern: tuple[int, int, int]) -> colour.RGB | None:
        back, front, strength = pattern
        if strength >= 9500:
            return self.colour(front) or (0, 0, 0)
        return self.colour(back) if back else None

    def scan_paragraphs(self) -> None:
        numbers: Counter[str] = Counter()
        page = self.background and self.background.fill() or colour.WHITE
        coloured = self.counts["pict"] + sum(box.fill() not in (None, colour.WHITE) for box in self.boxes if box is not self.background)
        for p in self.paragraphs:
            numbers[p.part] += 1
            where = f"{p.part}, paragraph {numbers[p.part]}" + (" (text box)" if p.box else "")
            ground = self.fill(p.fill) or next((f for row, cell in p.cells if cell < len(row.fills) and (f := self.fill(row.fills[cell]))), None)
            whole = unsure = ""
            if p.box:
                ground = ground or p.box.fill()
                if p.box.names.get("fHidden") == "1":
                    whole = "hidden object"
                elif _is_far(p.box.left) or _is_far(p.box.top):
                    whole = "object placed off the page"
                elif ground is None and coloured:
                    unsure = "another object may be behind it"
            elif _is_far(p.frame):
                whole = "paragraph placed off the page"
            pieces = []
            for texts, state in p.runs:
                text = "".join(texts)
                reason, note = (whole, "") if whole else self.hidden_reasons(state, ground or page, unsure)
                pieces.append((text, reason, note))
                if state.inserted and not reason:
                    self.report.add("info", "tracked insertion", where, text, "not accepted yet")
            self.report.add_pieces(pieces, where)

    def hidden_reasons(self, state: State, ground: colour.RGB, unsure: str) -> tuple[str, str]:
        if state.index and state.hidden:
            return "index entry", "not shown in the text"
        reasons, note = [], ""
        if state.hidden:
            reasons.append("hidden font effect")
        if state.size <= 2:
            reasons.append(f"tiny text ({state.size:g} pt)")
        if state.scale <= 10:
            reasons.append(f"characters squeezed to {state.scale}% width")
        own = self.fill(state.pattern) if not state.highlight else self.colour(state.highlight)
        letters = self.colour(state.colour)
        if colour.near(letters, own or ground):
            if not reasons and not own and not state.deleted:
                other = self.colour(state.back) if state.back else None
                note = "some programs show another background" if other and not colour.near(letters, other) else unsure
            reasons.append("text colour matches the background")
        if state.deleted:
            reasons.append("deleted text kept by tracked changes")
        return ", ".join(reasons), note

    def scan_unseen(self) -> None:
        add = self.report.add
        elsewhere = "".join("".join("".join(texts).split()) for p in self.paragraphs for texts, state in p.runs)
        for number, (text, author) in enumerate(self.comments, 1):
            add("medium", "comment", f"comment {number}", text, "not part of the printed page", author)
        for kind, text in self.unseen:
            if kind in LIMITS:
                add("medium" if len(text) > LIMITS[kind] else "info", "document property", kind, text)
            elif kind == "fldinst":
                add("info" if docx.FIELD_CODES.match(text) else "medium", "field code", "body", text)
            elif kind == "template":
                add("medium", "external reference", "template", note="may load content from elsewhere when opened", label=text)
            elif kind == "docvar":
                add("medium" if len(text) > 80 else "info", "document variable", "not shown in the document", text)
            elif kind in ("ffdeftext", "ffhelptext", "ffstattext"):
                add("medium" if len(text) > 80 else "info", "text of a form field", "not shown in the document", text)
            elif kind in ("listtext", "pntext"):
                if len(text) > 20:
                    add("medium", "text in place of a list number", "for old programs only", text)
            elif kind in DATA or kind == "bin":
                words = " ".join(w for w in text.split() if not re.fullmatch(r"[0-9a-fA-F]+", w))
                if len(words) > 40 and len(words.split()) > 5 and words.isprintable():
                    add("medium", "text among binary data", "not shown in the document", words)
            elif kind in FOR_OLD_PROGRAMS:
                rest = "\n".join(line.strip() for line in text.splitlines() if "".join(line.split()) not in elsewhere)
                if rest:
                    add("medium", "text for old programs only", "a copy that differs from the original", rest)
            elif kind in NAMES or kind in OTHERS:
                for name in text.split(";"):
                    if _is_sentence(name):
                        add("medium", "long text in a part with settings", "not shown in the document", name.strip())
            elif re.search(r"[^\W\d_]{2}", text) and not re.fullmatch(r"[0-9a-fA-F\s]+", text):
                add("medium", "text that programs skip", "a part of a kind that Word does not know", text)
        if len(text := "".join(self.substitutes)) >= 20:
            add("medium", "text for old programs only", "in place of special characters", text)
        for number, (name, value) in enumerate(self.properties, 1):
            add("medium" if docx.is_long_property(name, value) else "info", "custom document property", f"property {number}", value, "", name)
        for number, names in enumerate(self.objects, 1):
            where, label = f"picture or shape {number}", names.get("wzName", "")
            for key, text in names.items():
                if key in ("wzDescription", "wzTooltip", "pWrapPolygonText") and text:
                    add("medium" if len(text) > 300 else "info", "alternative text", where, text, "only shown on request", label)
                elif key == "gtextUNICODE":
                    self.report.add_pieces([(text, "", "")], where)
                elif key and _is_sentence(text):
                    add("medium", "long text among the properties of an object", where, text)
        rest = self.data[self.end:].strip(b"\0\x1a \t\r\n")
        if rest:
            text = rest.decode(self.encoding, "replace")
            add("high" if re.search(r"\w{2}", text) else "medium", "data after the end of the document", "the file", text[:100_000])
        if self.counts["objdata"]:
            add("medium", "embedded files", f"{self.counts['objdata']} in the file", note="check them separately")
        if self.counts["link"]:
            add("medium", "external reference", "object", note="may load content from elsewhere when opened")
        if self.counts["pict"]:
            add("info", "pictures", f"{self.counts['pict']} in the file", note="text inside pictures is not checked")


def scan(data: bytes, report: Report) -> None:
    document = Document(data, report)
    document.scan_paragraphs()
    document.scan_unseen()


def _changed(values: tuple[int, int, int], place: int, value: int) -> tuple[int, int, int]:
    return tuple(value if i == place else v for i, v in enumerate(values))  # type: ignore[return-value]


def _codec(name: str) -> str | None:
    name = {"cp936": "gbk", "cp65001": "utf-8", "cp10000": "mac_roman", "cp1361": "johab"}.get(name, name)
    try:
        return codecs.lookup(name).name
    except LookupError:
        return None


def _is_far(twips: int) -> bool:
    return twips < -1440 or twips > FAR_TWIPS


def _is_sentence(text: str) -> bool:
    return len(text) > 60 and len(text.split()) > 5 or sum(c > "\u3000" for c in text) > 40
