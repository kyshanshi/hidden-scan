"""OpenDocument files: texts, presentations, drawings and workbooks (.odt, .odp, .odg, .ods and their templates), also as
a single XML file (.fodt, .fodp, .fodg, .fods)."""
from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, replace

from . import colour, docx, invisible, xlsx
from .report import Report

OASIS = "urn:oasis:names:tc:opendocument:xmlns:"
PREFIXES = {
    f"{OASIS}office:1.0": "office", f"{OASIS}style:1.0": "style", f"{OASIS}text:1.0": "text", f"{OASIS}table:1.0": "table",
    f"{OASIS}drawing:1.0": "draw", f"{OASIS}presentation:1.0": "presentation", f"{OASIS}meta:1.0": "meta",
    f"{OASIS}datastyle:1.0": "number", f"{OASIS}form:1.0": "form", f"{OASIS}script:1.0": "script", f"{OASIS}chart:1.0": "chart",
    f"{OASIS}xsl-fo-compatible:1.0": "fo", f"{OASIS}svg-compatible:1.0": "svg", f"{OASIS}config:1.0": "config",
    f"{OASIS}animation:1.0": "anim", f"{OASIS}dr3d:1.0": "dr3d", f"{OASIS}manifest:1.0": "manifest",
    "http://www.w3.org/1999/xlink": "xlink", "http://purl.org/dc/elements/1.1/": "dc", "http://www.w3.org/1998/Math/MathML": "math",
    "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0": "loext",
    "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0": "calcext",
}
UNITS = {"pt": 1, "in": 72, "inch": 72, "cm": 72 / 2.54, "mm": 72 / 25.4, "pc": 12, "px": 0.75}
UNKNOWN = "unknown"           # a gradient, a picture or something else that cannot be compared
NONE = "none"                 # nothing is drawn
MAX_COMPARED = 200            # filled objects on a page that are compared with each text
MAX_STYLES = 50               # styles that are based on each other
PAGE = (595.0, 842.0)
DOCUMENTS = ("office:document-content", "office:document")
SHAPES = {"draw:frame", "draw:custom-shape", "draw:rect", "draw:ellipse", "draw:circle", "draw:line", "draw:polyline", "draw:polygon",
          "draw:regular-polygon", "draw:path", "draw:connector", "draw:caption", "draw:measure", "draw:control", "dr3d:scene"}
# Text in these is not part of the page, or is dealt with elsewhere
NOT_TEXT = {"svg:title", "svg:desc", "dc:creator", "dc:date", "meta:date-string", "meta:creator-initials", "office:binary-data",
            "office:change-info", "math:math", "text:tracked-changes", "table:tracked-changes", "office:scripts", "office:settings",
            "text:index-title-template", "office:event-listeners", "presentation:footer-decl", "presentation:header-decl",
            "presentation:date-time-decl", "office:annotation", "table:content-validations", "office:forms", "draw:layer-set"}
# Attributes that are long for good reasons, or dealt with elsewhere
HANDLED = {"draw:enhanced-path", "svg:d", "draw:points", "svg:points", "table:formula", "text:formula", "text:condition",
           "table:condition", "xlink:href", "office:string-value", "text:string-value", "text:string-value-if-true",
           "text:string-value-if-false", "table:expression", "table:cell-range-address",
           "office:title", "form:value", "form:current-value", "form:title", "form:help-text", "table:title"}


def _short(name: str) -> str:
    if isinstance(name, str) and name.startswith("{"):
        uri, _, tag = name[1:].partition("}")
        if uri in PREFIXES:
            return f"{PREFIXES[uri]}:{tag}"
    return name


def parse(xml: bytes) -> ET.Element:
    """Reads XML and writes its names the way they look in most files, such as text:p."""
    root = ET.fromstring(xml)
    for el in root.iter():
        el.tag = _short(el.tag)
        for key in [k for k in el.attrib if k.startswith("{")]:
            el.set(_short(key), el.attrib.pop(key))
    return root


def children(el: ET.Element, tag: str) -> list[ET.Element]:      # find() takes the colon for something else
    return [c for c in el if c.tag == tag]


def child(el: ET.Element, tag: str) -> ET.Element | None:
    return next((c for c in el if c.tag == tag), None)


def length(value: str | None) -> float | None:
    """A length in points."""
    m = re.fullmatch(r"\s*([-+]?[\d.]+)\s*([a-z]+)\s*", (value or "")[:40])
    try:
        return float(m[1]) * UNITS[m[2]] if m else None
    except (ValueError, KeyError):
        return None


def percent(value: str | None, default: float) -> float:
    m = re.fullmatch(r"\s*(-?[\d.]+)\s*%\s*", (value or "")[:40])
    try:
        return float(m[1]) if m else default
    except ValueError:
        return default


def reads_like_text(value: str) -> bool:
    """Whether a long value consists of words, not of numbers or codes."""
    letters = sum(c.isalpha() for c in value)
    return letters > 0.6 * len(value) and (value.count(" ") >= 8 or sum("\u3040" <= c <= "\u9fff" or c >= "\uac00" for c in value) >= 30)


# ---------------------------------------------------------------- Styles

class Styles:
    """The formatting of a style, including the styles it is based on. Kept as {kind of properties: {name: value}}."""

    def __init__(self, *places: ET.Element | None):
        self.found: dict[tuple[str, str], ET.Element] = {}
        self.defaults: dict[str, ET.Element] = {}
        self.data: dict[str, ET.Element] = {}
        self.known: dict[tuple[str, str | None], dict[str, dict[str, str]]] = {}
        for place in places:
            for el in place if place is not None else ():
                if el.tag == "style:style":
                    self.found[el.get("style:family") or "", el.get("style:name") or ""] = el
                elif el.tag == "style:default-style":
                    self.defaults[el.get("style:family") or ""] = el
                elif el.tag.startswith("number:"):
                    self.data[el.get("style:name") or ""] = el

    def of(self, family: str, name: str | None) -> dict[str, dict[str, str]]:
        key = family, name
        if key not in self.known:
            chain, el = [], self.found.get((family, name or ""))
            while el is not None and el not in chain and len(chain) < MAX_STYLES:
                chain.append(el)
                el = self.found.get((family, el.get("style:parent-style-name") or ""))
            merged: dict[str, dict[str, str]] = {}
            for style in (self.defaults.get(family), *reversed(chain)):
                for props in style if style is not None else ():
                    if props.tag.endswith("-properties"):
                        merged[props.tag] = merge(merged.get(props.tag, {}), props.attrib)
                if style is not None and (code := style.get("style:data-style-name")):
                    merged["code"] = {"name": code}
            self.known[key] = merged
        return self.known[key]

    def text(self, family: str, name: str | None) -> dict[str, str]:
        return self.of(family, name).get("style:text-properties", {})

    def hides_text(self, code: str | None) -> bool:
        """Whether a cell format shows nothing in place of a text."""
        el = self.data.get(code or "")
        return el is not None and el.tag == "number:text-style" and child(el, "number:text-content") is None and not any(
            (t.text or "").strip() for t in el.iter("number:text"))


def merge(below: dict[str, str], above: dict[str, str]) -> dict[str, str]:
    """Puts the properties of one style on top of those of another."""
    out = {**below, **above}
    if "fo:color" in above and "style:use-window-font-color" not in above:
        out.pop("style:use-window-font-color", None)
    if "fo:background-color" in above and "draw:fill" not in above:      # two ways to fill an object: the nearest one counts
        out.pop("draw:fill", None)
    if "draw:fill" in above and "fo:background-color" not in above:
        out.pop("fo:background-color", None)
    for key in ("fo:font-size", "style:font-size-asian"):
        if (value := above.get(key, "")).strip().endswith("%"):
            out[key] = f"{(length(below.get(key)) or 12) * percent(value, 100) / 100}pt"
    return out


def paint(props: dict[str, str]) -> colour.RGB | str:
    """What an object is filled with."""
    if props.get("style:background-transparency") and percent(props["style:background-transparency"], 0) > 50:
        return UNKNOWN
    kind = props.get("draw:fill")
    if kind in ("gradient", "bitmap", "hatch"):
        return UNKNOWN
    if kind == "solid":
        strength = percent(props.get("draw:opacity"), 100)
        return NONE if strength <= 5 else UNKNOWN if strength < 60 else colour.from_hex(props.get("draw:fill-color")) or UNKNOWN
    return NONE if kind == "none" else colour.from_hex(props.get("fo:background-color")) or NONE


# ---------------------------------------------------------------- Text

@dataclass(frozen=True)
class Place:
    """Where a paragraph sits: what is behind it, and whether something around it hides it."""
    name: str
    background: colour.RGB | str = colour.WHITE
    unsure: str = ""           # why the background may be another one
    hidden: str = ""
    doubt: str = ""            # why it may be shown after all
    text: tuple = ()           # what the paragraphs take over from the object they are in


def visibility(props: dict[str, str], place: Place, text: str) -> tuple[str, str]:
    """Why a piece of text cannot be seen, and a note if that is not certain."""
    if place.hidden and not place.doubt:
        return place.hidden, ""
    reasons, note = [], ""
    if props.get("text:display") == "none":
        reasons.append("hidden font effect")
    asian = any("\u2e80" <= c <= "\u9fff" or "\uac00" <= c <= "\ud7ff" for c in text)
    size = length(props.get("style:font-size-asian") if asian else None) or length(props.get("fo:font-size"))
    size = (12 if size is None else size) * percent((props.get("style:text-position") or "").strip().rpartition(" ")[2], 100) / 100
    if size <= 2:
        reasons.append(f"tiny text ({size:.3g} pt)")
    if (scale := percent(props.get("style:text-scale"), 100)) <= 10:
        reasons.append(f"characters squeezed to {scale:g}% width")
    if percent(props.get("loext:opacity"), 100) <= 5:
        reasons.append("transparent text")
    own = colour.from_hex(props.get("fo:background-color"))
    if props.get("style:use-window-font-color") != "true" and colour.near(
            colour.from_hex(props.get("fo:color")), own or (place.background if place.background != UNKNOWN else None)):
        if not reasons and not own:
            note = place.unsure or ("links can have a colour of their own" if "link" in props else "")
        reasons.append("text colour matches the background")
    if not reasons and props.get("text:display") == "condition":
        return "hidden font effect", "a condition decides whether it is shown"
    if not reasons and place.hidden:
        return place.hidden, place.doubt
    return ", ".join(reasons), note


class Reader:
    """Goes through the text of a document."""

    def __init__(self, styles: Styles, report: Report, page: tuple[float, float] | None):
        self.styles, self.report, self.page = styles, report, page
        self.numbers: dict[str, int] = {}
        self.comments = 0
        self.placed: set[ET.Element] = set()         # objects that scan_page() has dealt with
        self.behind_boxes = ""      # why a text box without a fill may have something dark behind it
        self.exact_rows = True      # False: a row is as high as its text needs, whatever its height says

    def number(self, name: str, kind: str) -> str:
        self.numbers[name] = self.numbers.get(name, 0) + 1
        return f"{name}, {kind} {self.numbers[name]}"

    def blocks(self, root: ET.Element, place: Place) -> None:
        """Everything below an element that contains paragraphs, tables, lists and so on."""
        stack: list[tuple[ET.Element, Place]] = [(root, place)]
        loose: list[str] = []
        while stack:
            el, place = stack.pop()
            if el.tag in ("text:p", "text:h"):
                self.paragraph(el, place)
                continue
            if el is not root and el.tag in SHAPES | {"draw:g", "draw:a"}:
                self.shape(el, place)
                continue
            if el.tag == "office:annotation":
                self.comment(el)
                continue
            if el.tag in NOT_TEXT or el.tag.endswith("-source") and el.tag.startswith("text:"):
                continue
            if el.tag == "table:table":
                self.table(el, place)
                continue
            if el.tag == "text:section":
                fill = colour.from_hex(self.styles.of("section", el.get("text:style-name")).get("style:section-properties", {}).get(
                    "fo:background-color"))
                place = replace(place, background=fill, unsure="") if fill else place
                if el.get("text:display") == "none" or el.get("text:is-hidden") == "true" and el.get("text:display") != "condition":
                    place = replace(place, hidden="hidden section", doubt="")
                elif el.get("text:display") == "condition":
                    place = replace(place, hidden="hidden section", doubt="a condition decides whether it is shown")
            loose += [t.strip() for t in (el.text, *(child.tail for child in el)) if t and t.strip()]
            stack.extend((child, place) for child in reversed(el))
        if loose:
            self.report.add("medium", "text outside of paragraphs", place.name, "\n".join(loose), "office programs do not show it")

    def table(self, table: ET.Element, place: Place) -> None:
        props = self.styles.of("table", table.get("table:style-name")).get("style:table-properties", {})
        if props.get("table:display") == "false":
            place = replace(place, hidden="hidden table", doubt="")
        fill = colour.from_hex(props.get("fo:background-color"))
        place = replace(place, background=fill) if fill else place
        if table.get("table:template-name"):
            place = replace(place, unsure="the style of the table may give it another background")
        columns: list[bool] = []
        for column in table.iter("table:table-column"):
            count = min(_int(column.get("table:number-columns-repeated"), 1), 1000)
            columns += [self.unseen(column, "table-column", "style:column-width")] * count
        stack = list(reversed(table))
        while stack:
            row = stack.pop()
            if row.tag in ("table:table-header-rows", "table:table-rows", "table:table-row-group"):
                stack.extend(reversed(row))
            elif row.tag in ("text:p", "text:h", "table:table") or row.tag in SHAPES or not row.tag.startswith("table:"):
                self.blocks(row, place)
            if row.tag != "table:table-row":
                continue
            fill = colour.from_hex(self.styles.of("table-row", row.get("table:style-name")).get("style:table-row-properties", {}).get(
                "fo:background-color"))
            line = replace(place, background=fill, unsure="") if fill else place
            if self.unseen(row, "table-row", "style:row-height"):
                line = replace(line, hidden="hidden table row", doubt="")
            at = 0
            for cell in row:
                if cell.tag not in ("table:table-cell", "table:covered-table-cell"):
                    continue
                name = cell.get("table:style-name") or row.get("table:default-cell-style-name")
                fill = paint(self.styles.of("table-cell", name).get("style:table-cell-properties", {}))
                here = replace(line, background=fill, unsure="") if fill != NONE else line
                if cell.tag == "table:covered-table-cell":
                    here = replace(here, hidden="table cell that another cell covers", doubt="")
                elif at < len(columns) and columns[at]:
                    here = replace(here, hidden="hidden table column", doubt="")
                at += min(_int(cell.get("table:number-columns-repeated"), 1), 1000)
                self.blocks(cell, here)

    def unseen(self, el: ET.Element, family: str, size: str) -> bool:
        props = self.styles.of(family, el.get("table:style-name")).get(f"style:{family}-properties", {})
        height = length(props.get(size)) if self.exact_rows and props.get("style:use-optimal-row-height") != "true" else None
        return el.get("table:visibility") in ("collapse", "filter") or height is not None and height < 1

    def paragraph(self, p: ET.Element, place: Place) -> None:
        name = p.get("text:style-name") or p.get("text:cond-style-name")
        style = self.styles.of("paragraph", name)
        fill = paint({k: v for k, v in style.get("style:paragraph-properties", {}).items() if k == "fo:background-color"})
        if fill != NONE:
            place = replace(place, background=fill, unsure="")
        where = self.number(place.name, "paragraph")
        pieces: list[tuple[str, str, str]] = []
        inside: list[ET.Element] = []
        base = merge(dict(place.text), style.get("style:text-properties", {}))
        for el in p.iter("text:hidden-paragraph"):
            if el.get("text:is-hidden") == "true":
                place = replace(place, hidden="hidden paragraph", doubt="")

        def put(text: str | None, props: dict[str, str]) -> None:
            if text:
                pieces.append((text, *visibility(props, place, text)))

        # Text, and what comes behind an element, in the order in which it is read
        stack: list[tuple[ET.Element | str, dict[str, str]]] = [(p, base)]
        while stack:
            el, props = stack.pop()
            if isinstance(el, str):
                put(el, props)
                continue
            own = el is p
            if not own and (el.tag in SHAPES or el.tag in ("draw:g", "draw:a", "office:annotation", "text:note")):
                inside.append(el)
                continue
            if not own and el.tag in NOT_TEXT:
                continue
            if el.tag == "text:s":
                put(" " * min(_int(el.get("text:c"), 1), 1000), props)
            elif el.tag in ("text:tab", "text:line-break"):
                put("\t" if el.tag == "text:tab" else "\n", props)
            elif el.tag == "text:script":
                self.report.add("medium", "script", where, el.text or "")
                continue
            elif el.tag in ("text:hidden-text", "text:conditional-text"):
                self.condition(el, where)
            elif el.get("text:display") == "none":
                if value := el.get("office:string-value") or "".join(el.itertext()):
                    self.report.add("medium" if len(value) > 40 else "info", "field that is not displayed", where, value)
                continue
            elif len(entry := el.get("text:string-value") or "") > 40:
                self.report.add("medium", "index entry", where, entry, "only shown in the index")
            if el.tag == "text:a":
                props = {**props, "link": "yes"}
                if len(tip := el.get("office:title") or "") > 100:
                    self.report.add("medium", "long tooltip of a link", where, tip)
            if not own and el.get("text:style-name") and el.tag != "text:ruby":
                props = merge(props, self.styles.text("text", el.get("text:style-name")))
            for child in reversed(el):
                if child.tail:
                    stack.append((child.tail, props))
                stack.append((child, props))
            put(el.text, props)
        self.report.add_pieces([(re.sub(r"[ \t\r\n]+", " ", t) if len(t) > 1 else t, reason, note) for t, reason, note in pieces], where)
        for el in inside:
            if el.tag == "office:annotation":
                self.comment(el)
            elif el.tag == "text:note":
                kind = "endnote" if el.get("text:note-class") == "endnote" else "footnote"
                for body in children(el, "text:note-body"):
                    self.blocks(body, replace(place, name=kind + "s"))
            else:
                self.shape(el, place)

    def condition(self, el: ET.Element, where: str) -> None:
        shown = "".join(el.itertext()).strip()
        for key in ("text:string-value", "text:string-value-if-true", "text:string-value-if-false"):
            value = (el.get(key) or "").strip()
            if value and value != shown:
                sure = key == "text:string-value" and el.get("text:is-hidden") == "true"
                self.report.add("high" if sure else "medium", "text of a condition that is not shown", where, value)

    def comment(self, el: ET.Element) -> None:
        self.comments += 1
        text = "\n".join("".join(p.itertext()) for p in el.iter() if p.tag in ("text:p", "text:h"))
        self.report.add("medium", "comment", f"comment {self.comments}", text, "not part of the page", "".join(c.text or "" for c in children(el, "dc:creator")))

    # ------------------------------------------------------------ Objects

    def shape(self, el: ET.Element, place: Place) -> None:
        """A text box or another object with text in it that belongs to a paragraph or a cell."""
        if el in self.placed:
            return
        if el.tag in ("draw:g", "draw:a"):
            for child in el:
                if child.tag not in NOT_TEXT:
                    self.shape(child, place)
            return
        if el.tag not in SHAPES:
            self.blocks(el, place)
            return
        fill = self.fill(el)
        x, y = position(el)
        if is_hidden(el):
            place = replace(place, hidden="hidden object", doubt="")
        elif self.page and (_beyond(x, 1600) or _beyond(y, 1600)):
            place = replace(place, hidden="object placed off the page", doubt="")
        if fill != NONE:
            place = replace(place, background=fill, unsure="")
        elif self.behind_boxes:
            place = replace(place, unsure=self.behind_boxes)
        self.inside(el, replace(place, name=place.name.partition(" (")[0] + " (text box)"))

    def fill(self, el: ET.Element) -> colour.RGB | str:
        if el.tag == "draw:frame" and any(c.tag in ("draw:image", "draw:object", "draw:object-ole") for c in el):
            return UNKNOWN
        return paint(self.graphic(el).get("style:graphic-properties", {}))

    def graphic(self, el: ET.Element) -> dict[str, dict[str, str]]:
        if name := el.get("presentation:style-name"):
            return self.styles.of("presentation", name)
        return self.styles.of("graphic", el.get("draw:style-name"))

    def inside(self, el: ET.Element, place: Place) -> None:
        look = merge(self.graphic(el).get("style:text-properties", {}),
                     self.styles.text("paragraph", el.get("draw:text-style-name")) if el.get("draw:text-style-name") else {})
        place = replace(place, text=tuple(look.items()))
        for child in el:
            if child.tag not in ("draw:image", "draw:enhanced-geometry", "draw:object", "draw:object-ole", "draw:plugin"):
                self.blocks(child, place)


def _int(value: str | None, default: int = 0) -> int:
    return int(value) if value and re.fullmatch(r"\d{1,9}", value) else default


def _beyond(value: float | None, far: float) -> bool:
    return value is not None and (value < -72 or value > far)


def position(el: ET.Element) -> tuple[float | None, float | None]:
    x, y = length(el.get("svg:x")), length(el.get("svg:y"))
    if m := re.search(r"translate\s*\(\s*([-\w.]{1,30})[\s,]+([-\w.]{1,30})\s*\)", el.get("draw:transform") or ""):
        x, y = (x or 0) + (length(m[1]) or 0), (y or 0) + (length(m[2]) or 0)
    if x is None and el.get("svg:x1"):
        x, y = length(el.get("svg:x1")), length(el.get("svg:y1"))
    return x, y


def is_hidden(el: ET.Element) -> bool:
    return el.get("draw:display") in ("none", "printer") or el.get("draw:layer") == "Invisible"


# ---------------------------------------------------------------- Pages of presentations and drawings

@dataclass(eq=False)
class Item:
    el: ET.Element
    level: int
    own: bool                  # False: it belongs to the master page
    hidden: bool
    rect: tuple[float, float, float, float] | None
    paint: colour.RGB | str

    def covers(self, other: tuple[float, float, float, float], share: float) -> bool:
        if not self.rect:
            return False
        width = min(self.rect[2], other[2]) - max(self.rect[0], other[0])
        height = min(self.rect[3], other[3]) - max(self.rect[1], other[1])
        return width > 0 and height > 0 and width * height >= share * (other[2] - other[0]) * (other[3] - other[1])


def objects(page: ET.Element, hidden_layers: set[str]):
    """The objects on a page from the back to the front, and whether they are hidden."""
    stack = [(el, False) for el in reversed(page)]
    while stack:
        el, hidden = stack.pop()
        hidden = hidden or is_hidden(el) or el.get("draw:layer") in hidden_layers
        if el.tag in ("draw:g", "draw:a"):
            stack.extend((child, hidden) for child in reversed(el))
        elif el.tag in SHAPES:
            yield el, hidden


def rectangle(el: ET.Element) -> tuple[float, float, float, float] | None:
    x, y = position(el)
    width, height = length(el.get("svg:width")), length(el.get("svg:height"))
    if x is None or y is None or width is None or height is None:
        return None
    if "rotate" in (el.get("draw:transform") or ""):       # turned around its corner: anywhere around it
        reach = (width ** 2 + height ** 2) ** 0.5
        return x - reach, y - reach, x + reach, y + reach
    return x, y, x + width, y + height


def scan_page(page: ET.Element, label: str, reader: Reader, master: tuple[ET.Element, Reader] | None, size: tuple[float, float],
              hidden_layers: set[str]) -> None:
    items: list[Item] = []
    background: colour.RGB | str = NONE
    look = reader.styles.of("drawing-page", page.get("draw:style-name")).get("style:drawing-page-properties", {})
    background = paint(look)
    if master:
        if background == NONE:
            background = paint(master[1].styles.of("drawing-page", master[0].get("draw:style-name")).get("style:drawing-page-properties", {}))
        if look.get("presentation:background-objects-visible") != "false":
            items = [Item(el, i, False, hidden, rectangle(el), master[1].fill(el)) for i, (el, hidden) in enumerate(objects(master[0], hidden_layers))]
    background = colour.WHITE if background == NONE else background
    items += [Item(el, len(items) + i, True, hidden, rectangle(el), reader.fill(el)) for i, (el, hidden) in enumerate(objects(page, hidden_layers))]
    solid = [i for i in items if i.paint != NONE and i.rect and not i.hidden and "rotate" not in (i.el.get("draw:transform") or "")]
    solid = sorted(solid, key=lambda i: (i.rect[2] - i.rect[0]) * (i.rect[3] - i.rect[1]), reverse=True)[:MAX_COMPARED]
    for number, item in enumerate((i for i in items if i.own), 1):
        el, rect, where = item.el, item.rect, f"{label}, object {number}"
        reader.placed.add(el)
        if page.tag == "style:master-page" and el.get("presentation:class"):      # prompts such as "Click to add text"
            if len(text := "".join(el.itertext()).strip()) > 400:
                reader.report.add("medium", "long text in a placeholder of a layout", where, text, "not shown on the slides")
            continue
        behind, hidden, doubt = item.paint, "", ""
        if item.hidden:
            hidden = "hidden object"
        elif rect and (rect[2] <= 0 or rect[3] <= 0 or rect[0] >= size[0] or rect[1] >= size[1]):
            hidden = "object placed off the slide"
        elif rect and any(i.level > item.level and i.covers(rect, 0.99) for i in solid):
            hidden, doubt = "text covered by another object", "it may be part of an animation"
        if behind in (NONE, UNKNOWN) and el.tag == "draw:frame" or behind == NONE:
            below = [i for i in solid if i.level < item.level and rect and i.covers(rect, 0.5)]
            behind = max(below, key=lambda i: i.level).paint if below else background
        reader.inside(el, Place(where, behind, hidden=hidden, doubt=doubt))


# ---------------------------------------------------------------- Sheets

@dataclass(eq=False)
class Cell:
    row: int
    column: int
    el: ET.Element
    style: str | None
    hidden: str


def scan_sheet(sheet: ET.Element, label: str, reader: Reader, report: Report) -> None:
    styles, out, cells = reader.styles, xlsx.Findings(), []
    columns: list[tuple[int, ET.Element]] = []       # the first column behind each group of columns
    end = 0
    for column in sheet.iter("table:table-column"):
        end += max(1, _int(column.get("table:number-columns-repeated"), 1))
        columns.append((end, column))
    at, coloured = 1, False
    for row in sheet.iter("table:table-row"):
        dark = reader.unseen(row, "table-row", "style:row-height")
        x, group = 1, 0
        for el in row:
            if el.tag not in ("table:table-cell", "table:covered-table-cell"):
                continue
            while group < len(columns) - 1 and columns[group][0] < x:
                group += 1
            column = columns[group][1] if columns else None
            style = el.get("table:style-name") or row.get("table:default-cell-style-name") or (
                column.get("table:default-cell-style-name") if column is not None else None)
            if len(el) or el.get("office:string-value") or el.get("table:formula"):
                hidden = "hidden row" if dark else "hidden column" if column is not None and reader.unseen(
                    column, "table-column", "style:column-width") else ""
                cells.append(Cell(at, x, el, style, hidden))
            x += max(1, _int(el.get("table:number-columns-repeated"), 1))
        at += max(1, _int(row.get("table:number-rows-repeated"), 1))

    kept = sheet.get("table:protected") == "true"
    with_text = [c for c in cells if child(c.el, "text:p") is not None]
    far = xlsx._far_away(with_text)
    lines: dict[int, list[str]] = {}
    for c in cells:
        name = xlsx._name(c.row, c.column)
        look = styles.of("table-cell", c.style)
        props = look.get("style:table-cell-properties", {})
        fill = paint(props)
        coloured = coloured or fill not in (NONE, colour.WHITE)
        is_text = c.el.get("office:value-type") in ("string", None)
        place = Place(label, colour.WHITE if fill == NONE else fill)
        whole = ""
        if c.el.tag == "table:covered-table-cell":
            whole = "cell that a merged cell covers"
        elif is_text and styles.hides_text(look.get("code", {}).get("name")):
            whole = "text hidden by a number format"
        elif kept and props.get("style:cell-protect") == "hidden-and-protected":
            whole = "cell that the protection of the sheet hides"
        shown, everything = [], []
        for number, p in enumerate(children(c.el, "text:p")):
            if number:
                shown.append("\n")
            for text, own in _pieces(p, merge(look.get("style:text-properties", {}), styles.text("paragraph", p.get("text:style-name"))
                                              if p.get("text:style-name") else {}), styles):
                everything.append(text)
                reason, note = visibility(own, place, text)
                if (whole or reason) and is_text and (text.strip() or invisible.count(text)):
                    out.add("medium" if note and not whole else "high", whole or reason, name, text, "" if whole else note)
                else:
                    shown.append(text)
        full = "".join(everything)
        value = c.el.get("office:string-value") or ""
        if value.strip() and "".join(value.split()) != "".join(full.split()):
            out.add("medium", "value that differs from the text in the cell", name, value)
        for text in xlsx._constants(c.el.get("table:formula")):
            if text not in full:
                out.add("medium", "text inside a formula", name, text, "not shown in the cell")
        for change in _rules(styles, c.style):
            after = merge(look.get("style:text-properties", {}), styles.text("table-cell", change))
            ground = paint(styles.of("table-cell", change).get("style:table-cell-properties", {}))
            if is_text and full.strip() and visibility(after, replace(place, background=ground if ground != NONE else place.background), full)[0]:
                out.add("medium", "text that a rule can hide", name, full, "conditional formatting")
                break
        for el in c.el:
            if el.tag in ("office:annotation",):
                reader.comment(el)
        text = "".join(shown)
        report.add_invisible(text, f"{label}, cell {name}")
        if not text.strip():
            continue
        if c.hidden:
            if is_text:
                out.add("medium", c.hidden, name, text)
            continue
        if id(c) in far and is_text:
            out.add("medium", "cell far away from the others", name, text)
        lines.setdefault(c.row, []).append(invisible.strip(text))
    out.report(label, report)
    report.visible.extend("\t".join(lines[row]) for row in sorted(lines))
    doubt = "the cells behind it may be coloured" if coloured else ""
    for number, (el, hidden) in enumerate(((el, hidden) for parent in sheet.iter() if parent.tag in ("table:table-cell", "table:shapes",
                                           "table:covered-table-cell") for el, hidden in objects(parent, set())), 1):
        fill = reader.fill(el)
        reader.inside(el, Place(f"{label}, object {number}", colour.WHITE if fill == NONE else fill, unsure=doubt if fill == NONE else "",
                                hidden="hidden object" if hidden else ""))


def _pieces(p: ET.Element, base: dict[str, str], styles: Styles):
    stack: list[tuple[ET.Element | str, dict[str, str]]] = [(p, base)]
    while stack:
        el, props = stack.pop()
        if isinstance(el, str):
            yield el, props
            continue
        if el.tag in NOT_TEXT:
            continue
        if el.tag == "text:s":
            yield " " * min(_int(el.get("text:c"), 1), 1000), props
        if el is not p and el.get("text:style-name"):
            props = merge(props, styles.text("text", el.get("text:style-name")))
        for child in reversed(el):
            if child.tail:
                stack.append((child.tail, props))
            stack.append((child, props))
        if el.text:
            yield el.text, props


def _rules(styles: Styles, name: str | None) -> list[str]:
    el = styles.found.get(("table-cell", name or ""))
    return [m.get("style:apply-style-name") or "" for m in children(el, "style:map")][:20] if el is not None else []


# ---------------------------------------------------------------- The document

def scan(data: bytes, report: Report) -> None:
    z = zipfile.ZipFile(io.BytesIO(data))
    if sum(i.file_size for i in z.infolist()) > docx.MAX_UNPACKED:
        report.not_checked = "unpacks to more than 500 MB"
        return
    names = z.namelist()
    if any(n.lower() == "encrypted-package" for n in names) or "META-INF/manifest.xml" in names and b"encryption-data" in z.read("META-INF/manifest.xml"):
        report.not_checked = "password protected"
        return
    parts = dict(docx.xml_parts(z, lambda z, info: parse(z.read(info))))
    contents = [n for n, root in parts.items() if root.tag in DOCUMENTS]
    if "content.xml" not in contents:
        report.not_checked = "no document text found in it"
        return
    for number, name in enumerate(sorted(contents, key=lambda n: n != "content.xml")):
        styles = parts.get(name.rpartition("content.xml")[0] + "styles.xml") if name.endswith("content.xml") else None
        scan_document(parts[name], styles, f"embedded document {number}, " if number else "", report)
    for name, root in parts.items():
        if root.tag == "office:document-meta":
            scan_properties(root, report)
        elif root.tag == "office:document-settings":
            _scan_settings(root, report)
        elif root.tag == "office:document-styles" and name.rpartition("styles.xml")[0] + "content.xml" not in contents:
            _scan_attributes(root, "an unused part of the file", report)
    if any(_macro(root) for root in parts.values()) or any(n.startswith("Scripts/") and not n.endswith("/") for n in names):
        report.add("high", "macros", "the file", note="do not enable them; their text was not checked")
    if embedded := sum(_is_embedded(z, i) for i in z.infolist()):
        report.add("medium", "embedded files", f"{embedded} in the file", note="check them separately")
    if pictures := sum(n.lower().startswith(("pictures/", "media/")) and not n.endswith("/") for n in names):
        report.add("info", "pictures", f"{pictures} in the file", note="text inside pictures is not checked")


def scan_flat(root: ET.Element, report: Report) -> None:
    """A document that is a single XML file."""
    scan_document(root, root, "", report)
    scan_properties(root, report)
    _scan_settings(root, report)
    if any(_macro(el) for el in root.iter("office:scripts")):
        report.add("high", "macros", "the file", note="do not enable them; their text was not checked")
    if pictures := sum(1 for el in root.iter("draw:image") if child(el, "office:binary-data") is not None):
        report.add("info", "pictures", f"{pictures} in the file", note="text inside pictures is not checked")


def _macro(root: ET.Element) -> bool:
    return root.tag.endswith("}module") and "script" in root.tag or root.tag == "office:scripts" and any(el.tag == "office:script" and (len(el) or el.text) for el in root)


def _is_embedded(z: zipfile.ZipFile, info: zipfile.ZipInfo) -> bool:
    if info.is_dir() or info.filename.lower().startswith(("pictures/", "media/", "thumbnails/", "objectreplacements/")):
        return False
    with z.open(info) as f:
        return f.read(4) == b"\xd0\xcf\x11\xe0"


def other_files(z: zipfile.ZipFile) -> list[zipfile.ZipInfo]:
    """Files in the package that are not part of the document, so that scan() says nothing about them."""
    return [i for i in z.infolist() if not i.is_dir() and not _is_part(z, i)]


def _is_part(z: zipfile.ZipFile, info: zipfile.ZipInfo) -> bool:
    if info.flag_bits & 1:
        return False
    with z.open(info) as f:
        start = f.read(8192)
    if info.filename == "mimetype":
        return start.startswith(b"application/vnd.oasis.opendocument.") and len(start) < 100
    if info.filename.lower().endswith((".xml", ".rdf", ".svm", ".svg")):
        try:
            root = _short(docx.root_tag(z, info))
        except (ET.ParseError, StopIteration):
            return False
        return root.startswith(("office:document", "manifest:")) or "openoffice.org/" in root or root.endswith(
            ("}RDF", "}document-signatures", "}svg"))
    readable = b"\0" not in start or start.startswith((b"PK\x03\x04", b"%PDF-", b"\xff\xfe", b"\xfe\xff"))
    return not start or not readable


def scan_document(content: ET.Element, other: ET.Element | None, prefix: str, report: Report) -> None:
    """The text of a document. `other` is the part that contains its styles and master pages."""
    other = other if other is not None else content
    common = child(other, "office:styles")
    styles = Styles(common, child(content, "office:automatic-styles"))
    outer = Styles(common, child(other, "office:automatic-styles"))
    layouts = {el.get("style:name"): child(el, "style:page-layout-properties") for el in other.iter("style:page-layout")}
    masters = {el.get("style:name"): el for el in other.iter("style:master-page")}
    hidden_layers = {el.get("draw:name") or "" for el in other.iter("draw:layer") if el.get("draw:display") in ("none", "printer")}

    def page_look(name: str | None) -> dict[str, str]:
        el = layouts.get(masters[name].get("style:page-layout-name")) if name in masters else None
        return el.attrib if el is not None else {}

    body = next(iter(child(content, "office:body") if child(content, "office:body") is not None else ()), None)
    if body is None:
        report.not_checked = "no document text found in it"
        return
    kind = body.tag
    reader, outside = Reader(styles, report, PAGE), Reader(outer, report, PAGE)
    if kind in ("office:presentation", "office:drawing"):
        word = "slide" if kind == "office:presentation" else "page"
        reader.exact_rows = outside.exact_rows = False
        loose = [el for el in body if el.tag != "draw:page"]
        pages = [(el, f"{word} {n}") for n, el in enumerate(children(body, "draw:page"), 1)]
        pages += [(el, f"master {n}") for n, el in enumerate(masters.values(), 1)]
        for page, label in pages:
            is_master = page.tag == "style:master-page"
            use = outside if is_master else reader
            name = page.get("style:name") if is_master else page.get("draw:master-page-name")
            look = page_look(name)
            size = length(look.get("fo:page-width")) or 960.0, length(look.get("fo:page-height")) or 540.0
            unseen = not is_master and styles.of("drawing-page", page.get("draw:style-name")).get(
                "style:drawing-page-properties", {}).get("presentation:visibility") == "hidden"
            before = len(report.visible)
            if unseen and (text := _plain(page)):
                report.add("medium", f"hidden {word}", prefix + label, text, "skipped during the presentation")
            scan_page(page, prefix + label, use, None if is_master or name not in masters else (masters[name], outside), size, hidden_layers)
            _scan_names(page, prefix + label, report)
            for notes in children(page, "presentation:notes"):
                lines = [_plain(el) for el in notes.iter("draw:frame") if el.get("presentation:class") in (None, "notes")]
                if not is_master and (text := "\n".join(line for line in lines if line and not line.isdigit())):     # no page number
                    report.add("medium", "speaker notes", prefix + label, text, "not shown during the presentation")
            for el in page.iter("office:annotation"):
                use.comment(el)
            rest = ET.Element("rest")
            rest.text = page.text
            rest.extend(el for el in page if el.tag not in SHAPES | {"draw:g", "draw:a", "presentation:notes", "office:annotation"}
                        and not el.tag.startswith(("anim:", "style:")))
            use.blocks(rest, Place(prefix + label, UNKNOWN))
            if unseen or is_master:
                del report.visible[before:]
        for el in loose:
            if el.tag in ("presentation:footer-decl", "presentation:header-decl", "presentation:date-time-decl"):
                text = "".join(el.itertext()).strip()
                report.add_invisible(text, prefix + "footer")
                if text:
                    report.add("medium" if len(text) > 200 else "info", "header or footer", prefix + "the slides", text)
    elif kind == "office:spreadsheet":
        sheets = list(children(body, "table:table"))
        for number, sheet in enumerate(sheets, 1):
            label = f"{prefix}sheet {number}"
            before = len(report.visible)
            unseen = styles.of("table", sheet.get("table:style-name")).get("style:table-properties", {}).get("table:display") == "false"
            if unseen and (text := _plain(sheet)):
                report.add("medium", "hidden sheet", label, text)
            scan_sheet(sheet, label, reader, report)
            _scan_names(sheet, label, report)
            if unseen:
                del report.visible[before:]
        _scan_workbook(body, prefix, report)
    else:
        look = page_look(next((name for el in content.iter("style:style") if (name := el.get("style:master-page-name"))), None)) or \
            page_look("Standard") or (page_look(next(iter(masters))) if masters else {})
        ground = paint(look)
        ground = colour.WHITE if ground == NONE else ground
        if any(use.fill(el) not in (NONE, colour.WHITE) for use, part in ((reader, body), *((outside, m) for m in masters.values()))
               for el in part.iter() if el.tag in SHAPES):
            reader.behind_boxes = outside.behind_boxes = "another object may be behind it"
        reader.blocks(body, Place(prefix + ("a chart" if kind == "office:chart" else "body"), ground))
        _scan_names(body, prefix + "body", report)
        for change in body.iter("text:deletion"):
            if text := _plain(change):
                report.add("high", "deleted text kept by tracked changes", prefix + "body", text)
    if kind not in ("office:presentation", "office:drawing"):
        for number, master in enumerate(masters.values(), 1):
            for part in master:
                if not part.tag.startswith("style:") or not len(part):
                    continue
                name = f"{prefix}{'footer' if 'footer' in part.tag else 'header'}" + (f" {number}" if len(masters) > 1 else "")
                if kind == "office:spreadsheet":
                    text = _plain(part)
                    if any(c.isalnum() for c in text):
                        report.add("medium" if len(text) > 200 else "info", "printed header or footer", name, text,
                                   "only shown on paper and in the page view")
                    before = len(report.visible)
                    outside.blocks(part, Place(name))
                    del report.visible[before:]
                else:
                    ground = paint(page_look(master.get("style:name")))
                    outside.blocks(part, Place(name, colour.WHITE if ground == NONE else ground))
    _scan_forms(content, prefix, report)
    _scan_fields(content, prefix, report)
    _scan_links(content, report)
    _scan_attributes(content, prefix + "the text", report)
    if other is not content:
        _scan_links(other, report)
        _scan_attributes(other, prefix + "the styles", report)


def _plain(root: ET.Element) -> str:
    return "\n".join(text for p in root.iter() if p.tag in ("text:p", "text:h") and (text := "".join(p.itertext()).strip()))


def _scan_names(root: ET.Element, part: str, report: Report) -> None:
    """Alternative texts of pictures and other objects."""
    for el in root.iter():
        if el.tag in ("svg:title", "svg:desc") and (text := (el.text or "").strip()):
            report.add("medium" if len(text) > 300 else "info", "alternative text", f"{part}, picture or shape", text, "only shown on request")


def _scan_workbook(body: ET.Element, prefix: str, report: Report) -> None:
    for el in body.iter("table:content-validation"):
        text = " ".join(filter(None, (m.get("table:title") or "" for m in el))) + " " + _plain(el)
        if text.strip():
            report.add("medium" if len(text) > 200 else "info", "input message", prefix + "a cell", text.strip(), "only shown when the cell is used")
    for number, el in enumerate((el for el in body.iter() if el.tag in ("table:named-expression", "table:named-range")), 1):
        for text in xlsx._constants(el.get("table:expression")):
            report.add("medium", "text in a defined name", f"{prefix}name {number}", text)
    for el in children(body, "table:tracked-changes"):
        if old := _plain(el):
            report.add("medium", "history of changes", prefix + "the file", old)


def _scan_forms(content: ET.Element, prefix: str, report: Report) -> None:
    number = 0
    for forms in content.iter("office:forms"):
        for el in forms.iter():
            if not el.tag.startswith("form:"):
                continue
            number += 1
            where = f"{prefix}form field {number}"
            value = " ".join(filter(None, (el.get("form:value"), el.get("form:current-value"), _plain(el)))).strip()
            if el.tag == "form:hidden" and value:
                report.add("medium", "hidden form field", where, value)
            elif value:
                report.add("info", "form field", where, value)
            if len(tip := " ".join(filter(None, (el.get("form:title"), el.get("form:help-text"))))) > 100:
                report.add("medium", "long help text of a form field", where, tip)


def _scan_fields(content: ET.Element, prefix: str, report: Report) -> None:
    """Values of variables that are declared but need not appear anywhere."""
    text = None
    for el in content.iter("text:user-field-decl"):
        value = (el.get("office:string-value") or "").strip()
        if value:
            text = _plain(content) if text is None else text
            if value not in text:
                report.add("medium" if len(value) > 40 else "info", "variable that is not shown", prefix + "the text", value)


def _scan_links(root: ET.Element, report: Report) -> None:
    for el in root.iter():
        if el.tag in ("text:a", "draw:a", "draw:area-rectangle", "draw:area-circle", "draw:area-polygon", "form:button"):
            continue
        target = el.get("xlink:href") or ""
        if re.match(r"(?:https?|ftp|file|smb|vnd\.sun\.star\.webdavs?):|//|\\\\", target, re.I):
            kind = {"draw:image": "image", "draw:object": "object", "text:section-source": "text of another document",
                    "table:table-source": "sheet of another document"}.get(el.tag, "other")
            report.add("medium", "external reference", kind, "", "may load content from elsewhere when opened", target)


def _scan_attributes(root: ET.Element, where: str, report: Report) -> None:
    for el in root.iter():
        for key, value in el.attrib.items():
            if len(value) > 100 and key not in HANDLED and reads_like_text(value):
                report.add("medium", "long text in an attribute", where, value, "never shown")


def _scan_settings(root: ET.Element, report: Report) -> None:
    for el in root.iter("config:config-item"):
        if len(text := (el.text or "").strip()) > 100 and reads_like_text(text):
            report.add("medium", "long text in the settings", "not shown in the document", text)


def scan_properties(root: ET.Element, report: Report) -> None:
    limits = {"dc:title": 150, "dc:subject": 80, "dc:description": 80, "meta:keyword": 80}
    number = 0
    for meta in root.iter("office:meta"):
        for el in meta:
            text, name = (el.text or "").strip(), el.tag.partition(":")[2]
            if el.tag == "meta:user-defined":
                number += 1
                label = el.get("meta:name") or ""
                if text or len(label) > 40:
                    report.add("medium" if docx.is_long_property(label, text) else "info", "custom document property", f"property {number}",
                               text, "", label)
            elif text and el.tag in limits:
                report.add("medium" if len(text) > limits[el.tag] else "info", "document property", name, text)
            elif len(text) > 80 and el.tag != "meta:generator" or len(text) > 200:
                report.add("medium", "document property", "a field that is normally short", text)
