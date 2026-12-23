"""Plain text, HTML, Markdown, XML and SVG."""
from __future__ import annotations

import bisect
import html
import re
from collections import Counter, deque

from . import colour, invisible
from .report import Report

VOID = {"area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"}
CLOSED_BY_NEXT = {"p", "li", "td", "th", "tr", "dt", "dd", "option"}     # their end tags are optional
BLOCKS = {"p", "div", "li", "tr", "table", "ul", "ol", "br", "hr", "section", "article", "header", "footer", "pre",
          "blockquote", "h1", "h2", "h3", "h4", "h5", "h6", "title"}
CLOSES_P = BLOCKS - {"br", "tr", "title", "li"}
NOT_TEXT = {"script", "style"}
NOT_SHOWN = {"template", "noscript", "iframe", "noembed", "noframes"}
RAW_TEXT = {"script", "style", "title", "textarea", "iframe", "noembed", "noframes", "xmp"}   # tags inside do not count
SVG_ATTRS = ("display", "visibility", "opacity", "font-size")
TEXT_ATTRS = {"alt", "title", "content", "value", "placeholder", "summary", "label"}      # and aria-*, data-*

# Every pattern here must take time in proportion to its input: a file must not be able to stall the scan
_NAME = re.compile(r"[^\s/>]+")
_GAP = re.compile(r"[\s/]*")
_ATTRIBUTE = re.compile(r"[^\s/>][^\s/>=]*")
_EQUALS = re.compile(r"\s*=\s*")
_BARE_VALUE = re.compile(r"[^\s>]+")
_COMMENT_END = re.compile("--!?>")
_SIMPLE_SELECTOR = re.compile(r"^(?:[a-z][\w-]*)?[.#][\w-]+$|^[a-z][\w-]*$", re.I)
_MD_COMMENT = re.compile(r"^ {0,3}\[[^\]\n]{1,200}\]:[ \t]{0,20}<?#?>?[ \t]{1,20}(?:\"(.+)\"|'(.+)'|\((.+)\))[ \t]*$", re.M)
# <!--[if mso]> ... <![endif]-->, which Office writes into web pages and mails for its own programs
_CONDITION = re.compile(r"\s*(?:<!)?\[(?:if(?:[!()&|\s\d.]|mso|gte|lte|gt|lt|ie|vml|support\w{1,30}){1,40}|endif)\](?:>(?:\s*<!)?)?", re.I)
_LINE_COMMENT = re.compile(r"(?:^|(?<=[\s;{}(),]))//([^\n]*)", re.M)
_SCRIPT_TYPE = re.compile(r"$|module$|importmap$|speculationrules$|.*(java|ecma|live|type)script|.*(babel|jsx)")
_WORD = re.compile(r"[\u3040-\u30ff\u3400-\u9fff]{2}|[^\W\d_]{2,}")
_FENCE = re.compile(r"^ {0,3}(```+|~~~+)(.*)", re.S)


def _without_css_comments(css: str) -> str:
    out, pos = [], 0
    while (start := css.find("/*", pos)) >= 0:
        out.append(css[pos:start])
        end = css.find("*/", start + 2)
        if end < 0:
            return "".join(out)
        pos = end + 2
    return "".join(out) + css[pos:]


def declarations(style: str) -> dict[str, str]:
    out = {}
    for part in _without_css_comments(style).split(";"):
        name, _, value = part.partition(":")
        out[name.strip().lower()] = value.replace("!important", "").strip()[:200].lower()
    return out


def _size(value: str) -> float | None:
    """A CSS length as a number of pixels, roughly. None if it is not a plain length."""
    m = re.match(r"^(-?\d*\.?\d+)(px|pt|em|rem|%|vw|vh)?$", value)
    if not m:
        return None
    return float(m[1]) * {"em": 16, "rem": 16, "vw": 10, "vh": 10, "%": 0.16}.get(m[2] or "px", 1)


def css_reason(d: dict[str, str]) -> str:
    """Why these declarations hide an element, or ''. Colours are handled separately."""
    def size(name: str, default: float) -> float:
        value = _size(d.get(name, ""))
        return default if value is None else value

    if d.get("display") == "none":
        return "display: none"
    if d.get("visibility") in ("hidden", "collapse"):
        return f"visibility: {d['visibility']}"
    opacity = d.get("opacity", "")
    if re.fullmatch(r"\d*\.?\d+%?", opacity) and float(opacity.rstrip("%")) / (100 if "%" in opacity else 1) <= 0.05:
        return "transparent"
    if d.get("color") == "transparent" or re.search(r"rgba\([^)]*,\s*0?\.?0+\s*\)", d.get("color", "")):
        return "transparent text"
    if size("font-size", 16) <= 2:
        return "tiny text"
    if d.get("position") in ("absolute", "fixed") and min(size("left", 0), size("top", 0), size("right", 0)) <= -500:
        return "placed off the page"
    if size("text-indent", 0) <= -500 or min(size("margin-left", 0), size("margin-top", 0)) <= -900:
        return "placed off the page"
    if re.search(r"rect\((0|1)(px)?[\s,]+(0|1)(px)?[\s,]+(0|1)(px)?[\s,]+(0|1)(px)?\)", d.get("clip", "")) \
            or re.search(r"inset\((50|100)%|circle\(0", d.get("clip-path", "")):
        return "clipped away"
    if re.search(r"scale\(0(\.0+)?\)", d.get("transform", "")):
        return "scaled to nothing"
    if d.get("overflow", "") in ("hidden", "clip") and min(size("width", 99), size("height", 99), size("max-height", 99)) <= 1:
        return "cut off by its box"
    return ""


class Stylesheet:
    """The simple rules (.class, #id, tag, tag.class) of the page's own <style> blocks that hide something."""

    def __init__(self, page: str):
        self.reasons: dict[str, str] = {}
        low = page.lower() if page.isascii() else "".join(c.lower() if c.isascii() else c for c in page)
        self.present = 'rel="stylesheet' in low or "rel='stylesheet" in low or "rel=stylesheet" in low
        pos = 0
        while (start := low.find("<style", pos)) >= 0:
            self.present = True
            body, end = low.find(">", start) + 1, low.find("</style", start)
            pos = end = len(page) if end < 0 else end
            if body:
                self._read(_without_css_comments(page[body:end]))

    def _read(self, css: str) -> None:
        selectors, last = None, 0
        for m in re.finditer("[{}]", css):
            chunk, last = css[last:m.start()], m.end()
            if m.group() == "{":        # for @media and the like, the rules inside follow
                selectors = chunk
            elif selectors is not None:
                if reason := css_reason(declarations(chunk)):
                    for selector in selectors.split(","):
                        if _SIMPLE_SELECTOR.match(selector.strip()):
                            self.reasons[selector.strip()] = reason
                selectors = None

    def reason(self, tag: str, attrs: dict[str, str]) -> str:
        if not self.reasons:
            return ""
        names = ["." + c for c in attrs.get("class", "").split()] + (["#" + attrs["id"]] if attrs.get("id") else [])
        return next((self.reasons[s] for n in names for s in (n, tag + n) if s in self.reasons), self.reasons.get(tag, ""))


class _Open:
    """An element that has been opened and not closed yet."""

    def __init__(self, tag: str, start: int):
        self.tag, self.start = tag, start
        self.kind = ""                      # why the element is hidden; set on the outermost hidden element only
        self.level = "high"
        self.note = ""
        self.background: colour.RGB | None = None
        self.colour: colour.RGB | None = None
        self.texts: list[str] = []


class _Reader:
    """Reads markup the way a browser does, in one pass.

    html.parser is not used because its treatment of broken markup differs from browsers and between Python versions,
    and because some inputs make it take minutes.
    """

    def __init__(self, source: str, kind: str, report: Report):
        self.source, self.kind, self.report = source, kind, report
        self.css = Stylesheet(source)
        self.line_starts = [0] + [m.end() for m in re.finditer("\n", source)]
        self.stack: list[_Open] = []
        self.open_tags: Counter[str] = Counter()
        self.hidden: _Open | None = None
        self.shown: list[str] = []
        self.cuts: list[tuple[int, int]] = []     # hidden stretches of the source

    def line_of(self, offset: int) -> int:
        return bisect.bisect_right(self.line_starts, offset)

    def add(self, level: str, kind: str, start: int, text: str, note: str = "not shown on the page") -> None:
        self.report.add(level, kind, f"line {self.line_of(start)}", text.strip(), note)

    def read(self) -> None:
        source, end = self.source, len(self.source)
        blocks = deque(_code_blocks(source) if self.kind == "markdown" else ())
        pos = 0
        while pos < end:
            while blocks and blocks[0][0] < pos:
                blocks.popleft()
            tag = source.find("<", pos)
            stop = end if tag < 0 else tag
            if blocks and blocks[0][0] <= stop:
                start, after = blocks.popleft()
                if not self.stack:      # inside raw HTML a fence does not make a code block
                    self._text(pos, start)
                    self.shown.append(source[start:after])
                    if "<!--" in source[start:after]:
                        self.add("info", "comment inside a code block", start, source[start:after], "shown as code")
                    pos = after
                    continue
            self._text(pos, stop)
            pos = self._markup(stop) if stop < end else end
        if self.stack:
            self._close(0, end)

    def _text(self, start: int, end: int, plain: bool = False) -> None:
        if start < end:
            text = self.source[start:end]
            (self.hidden.texts if self.hidden else self.shown).append(text if plain else html.unescape(text))

    def _markup(self, pos: int) -> int:
        """Handle whatever starts with the '<' at pos. Returns where it ends."""
        source, end = self.source, len(self.source)
        following = source[pos + 1:pos + 2]
        if source.startswith("<!--", pos):
            if m := re.compile("-?>").match(source, pos + 4):       # browsers end the comment right there
                return m.end()
            m = _COMMENT_END.search(source, pos + 4)
            return self._comment(pos, pos + 4, m.start() if m else end, m.end() if m else end)
        if self.kind == "xml" and source.startswith("<![CDATA[", pos):
            close = source.find("]]>", pos)
            self._text(pos + 9, end if close < 0 else close, plain=True)
            return end if close < 0 else close + 3
        is_tag = following.isascii() and following.isalpha() or following == "/" and re.match("[a-zA-Z]", source[pos + 2:pos + 3])
        if is_tag:
            return self._tag(pos)
        if following in ("!", "?", "/") and following:
            close = source.find(">", pos)
            inner_end = end if close < 0 else close
            after = end if close < 0 else close + 1
            if re.match(r"<!doctype\b|<\?xml\b", source[pos:pos + 12], re.I) and inner_end - pos < 300:
                return after
            return self._comment(pos, pos + 2, inner_end, after)
        self._text(pos, pos + 1)
        return pos + 1

    def _comment(self, start: int, text_start: int, text_end: int, end: int) -> int:
        text = self.source[text_start:text_end]
        if self.hidden:
            self.hidden.texts.append(text)
        elif self.kind == "html" and self._is_for_office(text):
            self.add("info", "comment for Office programs", start, text)
            self.cuts.append((start, end))
        elif text.strip():
            self.add("medium", "comment", start, text)
            self.cuts.append((start, end))
        return end

    @staticmethod
    def _is_for_office(text: str) -> bool:
        """Whether a comment is a condition for Office around some layout, not around a message."""
        if not (m := _CONDITION.match(text)):
            return False
        inside = _Reader(text[m.end():], "html", Report(""))
        inside.read()
        return not inside.report.suspicious and len("".join(inside.shown).split()) < 6

    def _tag(self, pos: int) -> int:
        source, end = self.source, len(self.source)
        closing = source[pos + 1] == "/"
        name = _NAME.match(source, pos + 1 + closing)
        tag, at = name.group().lower(), name.end()
        attrs: dict[str, str] = {}
        while (at := _GAP.match(source, at).end()) < end and source[at] != ">":
            key = _ATTRIBUTE.match(source, at)
            at, value = key.end(), ""
            if equals := _EQUALS.match(source, at):
                at = equals.end()
                if source[at:at + 1] in ("'", '"'):
                    close = source.find(source[at], at + 1)
                    close = end if close < 0 else close
                    value, at = source[at + 1:close], close + 1
                elif bare := _BARE_VALUE.match(source, at):
                    value, at = bare.group(), bare.end()
            attrs.setdefault(key.group().lower(), html.unescape(value))
        if at >= end:       # browsers drop a tag that is never finished
            if end - pos > 40:
                self.add("medium", "unfinished tag at the end", pos, source[pos:])
                self.cuts.append((pos, end))
            return end
        after = at + 1
        if tag in BLOCKS:
            self.shown.append("\n")
        if closing:
            if self.open_tags[tag]:
                index = next(i for i in range(len(self.stack) - 1, -1, -1) if self.stack[i].tag == tag)
                self._close(index, after)
            return after
        self._attributes(attrs, pos)
        top = self.stack[-1].tag if self.stack else ""
        if top == tag and tag in CLOSED_BY_NEXT or top == "p" and tag in CLOSES_P:
            self._close(len(self.stack) - 1, pos)
        if tag in VOID:
            return after
        self._open(tag, attrs, pos)
        if source[at - 1] == "/" and (self.kind == "xml" or self.open_tags["svg"] or self.open_tags["math"]):
            self._close(len(self.stack) - 1, after)
        elif tag in RAW_TEXT and self.kind != "xml":
            close = re.compile(rf"</{tag}(?=[\s/>])", re.I).search(source, after)
            inner_end = close.start() if close else end
            if tag not in NOT_TEXT:
                self._text(after, inner_end)
            else:
                self._code(tag, attrs.get("type", "").strip().lower() if tag == "script" else "", after, inner_end)
            return inner_end
        return after

    def _code(self, tag: str, kind: str, start: int, end: int) -> None:
        """What a script or style sheet says to its reader rather than to the browser."""
        code = self.source[start:end]
        if "json" in kind:
            if len(_WORD.findall(code)) >= 8:
                self.add("info", "data in a script element", start, code)
        elif not _SCRIPT_TYPE.match(kind) or not re.search("[{}();=@]", code):
            if len(_WORD.findall(code)) >= 8:
                self.add("medium", f"text in a {tag} element", start, code)
        else:
            comments, pos = _LINE_COMMENT.findall(code) if tag == "script" else [], 0
            while (begin := code.find("/*", pos)) >= 0:
                pos = code.find("*/", begin + 2)
                comments.append(code[begin + 2:pos if pos >= 0 else len(code)])
                if pos < 0:
                    break
            if words := sum(len(_WORD.findall(text)) for text in comments):
                self.add("medium" if words >= 8 else "info", f"comment in a {tag} element", start, "\n".join(text.strip() for text in comments))

    def _attributes(self, attrs: dict[str, str], pos: int) -> None:
        for name, value in attrs.items():
            text = value.strip()
            if len(text) >= 80 and text.count(" ") >= 4 and (name in TEXT_ATTRS or name.startswith(("aria-", "data-"))):
                self.add("medium" if len(text) > 300 and text[0] not in "[{" else "info", "text in an attribute", pos, text)

    def _open(self, tag: str, attrs: dict[str, str], pos: int) -> None:
        el, parent = _Open(tag, pos), self.stack[-1] if self.stack else None
        self.stack.append(el)
        self.open_tags[tag] += 1
        style = declarations(attrs.get("style", ""))
        el.background = colour.from_css(style.get("background-color") or style.get("background") or attrs.get("bgcolor", "")) \
            or (parent.background if parent else None)
        el.colour = colour.from_css(style.get("color") or (attrs.get("color", "") if tag == "font" else "")) \
            or (parent.colour if parent else None)
        if self.hidden or tag in NOT_TEXT:
            return
        svg = {k: attrs[k].lower() for k in SVG_ATTRS if k in attrs}
        if reason := css_reason({**svg, **style}):
            el.kind = f"element hidden with CSS ({reason})"
        elif "hidden" in attrs:
            el.kind = "element with the hidden attribute"
        elif tag in NOT_SHOWN:
            el.kind, el.level, el.note = f"text in a {tag} element", "medium", "normally not shown on the page"
        elif reason := self.css.reason(tag, attrs):
            el.kind, el.level = f"element hidden by the page's style sheet ({reason})", "medium"
            el.note = "may be a menu or similar that opens later"
        elif ("color" in style or tag == "font") and colour.near(el.colour, el.background or colour.WHITE):
            el.kind = "text colour matches the background"
            if el.background is None and self.css.present:
                el.level, el.note = "medium", "the style sheet may set another background"
        if el.kind:
            self.hidden = el

    def _close(self, index: int, end: int) -> None:
        """Close the element at this place in the stack and everything opened inside it."""
        closed = self.stack[index:]
        del self.stack[index:]
        self.open_tags.subtract(el.tag for el in closed)
        if self.hidden is None or not any(el is self.hidden for el in closed):
            return
        el, self.hidden = self.hidden, None
        text = " ".join("".join(el.texts).split(" "))
        if text.strip() or invisible.count(text):
            self.add(el.level, el.kind, el.start, text, el.note)
            self.cuts.append((el.start, end))


def _code_blocks(text: str):
    """Where the fenced code blocks of a Markdown file start and end.

    Only blocks that every renderer agrees on: after an empty line, and closed again. A comment in anything else is
    treated as hidden, so a half-finished fence cannot be used to pass one off as an example.
    """
    fence, start, pos, after_blank = "", 0, 0, True
    for line in text.splitlines(keepends=True):
        m = _FENCE.match(line)
        if fence:
            if m and m[1][0] == fence[0] and len(m[1]) >= len(fence) and not m[2].strip():
                yield start, pos + len(line)
                fence = ""
        elif m and after_blank and not (m[1][0] == "`" and "`" in m[2]):
            fence, start = m[1], pos
        after_blank = not line.strip()
        pos += len(line)


def scan(text: str, kind: str, report: Report) -> None:
    """kind is 'html', 'markdown', 'xml' or 'text'."""
    for number, line in enumerate(text.split("\n"), 1):
        report.add_invisible(line, f"line {number}")
    if kind == "text":
        report.visible.append(invisible.strip(text))
        return
    reader = _Reader(text, kind, report)
    reader.read()
    if kind == "html":
        lines = (line.strip() for line in "".join(reader.shown).split("\n"))
        report.visible.append(invisible.strip("\n".join(line for line in lines if line)))
        return
    cuts = reader.cuts
    if kind == "markdown":
        code = {n for start, end in _code_blocks(text) for n in range(reader.line_of(start), reader.line_of(end - 1) + 1)}
        for m in _MD_COMMENT.finditer(text):
            if reader.line_of(m.start()) not in code:
                reader.add("medium", "Markdown comment", m.start(), next(g for g in m.groups() if g))
                cuts.append(m.span())
    shown, pos = [], 0
    for start, end in sorted(cuts):
        shown.append(text[pos:max(pos, start)])
        pos = max(pos, end)
    report.visible.append(invisible.strip("".join(shown) + text[pos:]))
