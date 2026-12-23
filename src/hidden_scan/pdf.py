"""PDF files.

Extracted text is compared with what the page looks like when it is drawn. That finds text in any colour
that blends into its background, and leaves white text on a dark slide alone. Whether something covers a
text shows when the page is drawn a second time without its text.
"""
from __future__ import annotations

import re

from . import colour, glyphs, invisible
from .report import Report

MAX_SIDE = 2400         # pixels; keeps huge posters from using up the memory
MIN_CONTRAST = 24       # of 255: text whose surroundings vary less than this cannot be read
DRAWS_NOTHING = 3       # text rendering mode that draws nothing
LIMITS = {"title": 150, "author": 150, "subject": 80, "keywords": 80, "creator": 80, "producer": 80}
HIDDEN_NOTE_FLAGS = 2 | 32     # annotation flags: hidden, no view
COVERS = ("fill-image", "fill-path", "fill-shade", "fill-imgmask")
MAX_COMPARED = 200      # things on a page that are compared with each text, the largest ones first
MAX_REPLACED = 5_000_000        # characters of replacement texts looked at in one file
# Any letter of a name can also be written as its number
ACTUAL_TEXT = re.compile(b"/" + b"".join(b"(?:%c|#(?i:%02x))" % (c, c) for c in b"ActualText") + rb"\s*(?=[(<])")
STRING_PARTS = re.compile(rb"[^()\\]+|[()]|\\(?:([0-7]{1,3})|(\r\n|.)|$)", re.DOTALL)
ESCAPES = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"", b"f": b"", b"\n": b"", b"\r": b"", b"\r\n": b""}
LONGEST_LIGATURES = 26  # characters: the two longest Arabic ones together


class Rendered:
    """A page drawn as pixels."""

    def __init__(self, page, pymupdf):
        rect = page.rect
        self.zoom = min(2.0, MAX_SIDE / max(rect.width, rect.height, 1))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(self.zoom, self.zoom), colorspace=pymupdf.csRGB, alpha=False)
        self.width, self.height, self.stride = pix.width, pix.height, pix.stride
        self.samples = bytes(pix.samples)
        self.left, self.top = rect.x0, rect.y0

    def channels(self, box) -> list[bytes] | None:
        """The red, green and blue values of the pixels in a box, or None if it is not on the page."""
        x0 = max(0, int((box.x0 - self.left) * self.zoom))
        x1 = min(self.width, int((box.x1 - self.left) * self.zoom) + 1)
        y0 = max(0, int((box.y0 - self.top) * self.zoom))
        y1 = min(self.height, int((box.y1 - self.top) * self.zoom) + 1)
        if x1 <= x0 or y1 <= y0:
            return None
        step = (x1 - x0) * (y1 - y0) // 200_000 + 1      # large text does not need every row
        rows = b"".join(self.samples[y * self.stride + x0 * 3:y * self.stride + x1 * 3] for y in range(y0, y1, step))
        return [rows[i::3] for i in range(3)]


def scan(data: bytes, report: Report) -> None:
    try:
        import pymupdf
    except ImportError:
        report.not_checked = 'PDF support is not installed: pip install "hidden-scan[pdf]"'
        return
    pymupdf.TOOLS.mupdf_display_errors(False)      # its messages can quote the file
    pymupdf.TOOLS.mupdf_display_warnings(False)
    with pymupdf.open(stream=data, filetype="pdf") as doc:
        if doc.needs_pass:
            report.not_checked = "password protected"
            return
        _scan_document(doc, report)
        without_text = WithoutText(data, pymupdf)
        letters = glyphs.Letters()
        spans: list[tuple[int, str, str]] = []
        pymupdf.TOOLS.set_subset_fontnames(True)       # two fonts of the same name can be different ones
        try:
            for number, page in enumerate(doc, 1):
                spans += _scan_page(page, number, report, pymupdf, without_text, letters)
        finally:
            pymupdf.TOOLS.set_subset_fontnames(False)
        _scan_fonts(doc, spans, letters, report)
        _scan_replacements(doc, "".join(text for _, _, text in spans), report)


def _scan_document(doc, report: Report) -> None:
    for key, limit in LIMITS.items():
        text = (doc.metadata or {}).get(key) or ""
        if text.strip() and (len(text) > limit or key not in ("creator", "producer")):
            report.add("medium" if len(text) > limit else "info", "document property", key, text)
    xmp = doc.get_xml_metadata() or ""
    if len(xmp) > 5000:
        report.add("info", "long XMP metadata", "the file", xmp)
    for i, name in enumerate(doc.embfile_names(), 1):
        report.add("medium", "embedded file", f"file {i}", note="check it separately", label=name)
    for i, layer in enumerate((doc.get_ocgs() or {}).values(), 1):
        if not layer.get("on", True):
            report.add("medium", "layer that is switched off", f"layer {i}", note="whatever is on it is not shown",
                       label=str(layer.get("name") or ""))
    for xref in range(1, doc.xref_length()):
        try:
            obj = doc.xref_object(xref, compressed=True)
        except Exception:       # a damaged object cannot run either
            continue
        if "/JavaScript" in obj or "/JS(" in obj or "/JS " in obj or "/JS<" in obj:
            report.add("medium", "JavaScript", "the file")
            break


class WithoutText:
    """A second copy of the file with the text taken out, to see whether a text makes any difference."""

    def __init__(self, data: bytes, pymupdf):
        self.data, self.pymupdf = data, pymupdf
        self.doc = None

    def page(self, number: int) -> tuple[Rendered, list] | None:
        """How a page looks without its text, and the places where some of it could not be taken out."""
        lib = self.pymupdf
        self.doc = self.doc or lib.open(stream=self.data, filetype="pdf")
        page = self.doc[number - 1]
        page.set_rotation(0)
        try:
            page.add_redact_annot(page.rect, fill=False, cross_out=False)
            page.apply_redactions(images=lib.PDF_REDACT_IMAGE_NONE, graphics=lib.PDF_REDACT_LINE_ART_NONE,
                                  text=lib.PDF_REDACT_TEXT_REMOVE)
        except Exception:       # PyMuPDF raises many kinds; the page then counts as readable
            return None
        return Rendered(page, lib), [lib.Rect(span["bbox"]) for span in page.get_texttrace()]


def _covered(page, number: int, spans: list[dict], rendered: Rendered, without_text: WithoutText, pymupdf) -> dict[int, str]:
    """Texts that something else is drawn over, so that the page looks the same without them."""
    things = [(place, kind, pymupdf.Rect(box)) for place, (kind, box) in enumerate(page.get_bboxlog()) if kind in COVERS]
    things = sorted(things, key=lambda t: t[2].get_area(), reverse=True)[:MAX_COMPARED]
    over: dict[int, list] = {}
    for i, span in enumerate(spans):
        box = pymupdf.Rect(span["bbox"])
        above = [(place, kind, rect) for place, kind, rect in things
                 if place > span["seqno"] and (rect & box).get_area() >= 0.9 * box.get_area() > 0]
        if above:
            over[i] = above
    if not over or (plain := without_text.page(number)) is None:
        return {}
    found = {}
    for i, above in over.items():
        box = pymupdf.Rect(spans[i]["bbox"])
        before, after = rendered.channels(box), plain[0].channels(box)
        if before is None or after is None or any(rect.intersects(box) for rect in plain[1]):
            continue
        if all(abs(x - y) <= 8 for a, b in zip(before, after) for x, y in zip(a, b)):
            _, kind, rect = max(above)
            if kind != "fill-image":
                found[i] = "text covered by something else"
            else:
                whole_page = (rect & page.rect).get_area() > 0.6 * page.rect.get_area()
                found[i] = "text under a picture of the whole page" if whole_page else "text covered by a picture"
    return found


def _scan_page(page, number: int, report: Report, pymupdf, without_text: WithoutText,
               letters: glyphs.Letters) -> list[tuple[int, str, str]]:
    """Returns the readable pieces of text with their page and font."""
    where = f"page {number}"
    page.set_rotation(0)        # so that text positions and pixels use the same axes
    has_pictures = bool(page.get_images())
    rendered = Rendered(page, pymupdf)
    hidden: dict[str, list[str]] = {}
    readable = []
    for span in page.get_texttrace():
        text = _span_text(span)
        if not text.strip() and not invisible.count(text):
            continue
        if reasons := _hidden_reasons(span, page, rendered, pymupdf):
            hidden.setdefault(", ".join(reasons), []).append(text)
        else:
            readable.append(span)
    covered = _covered(page, number, readable, rendered, without_text, pymupdf)
    for i, reason in covered.items():
        hidden.setdefault(reason, []).append(_span_text(readable[i]))
    readable = [span for i, span in enumerate(readable) if i not in covered]
    visible = [_span_text(span) for span in readable]
    letters.look_at(page, readable, pymupdf)
    for reason, texts in hidden.items():
        scanned = has_pictures and reason.startswith(("invisible rendering mode", "text under a picture of the whole page"))
        report.add("medium" if scanned else "high", reason, where, "".join(texts),
                   "the page has pictures, so this may be the text layer of a scan" if scanned else "")
    report.add_invisible("".join(visible), where)

    for i, note in enumerate(page.annots() or [], 1):
        text = ((note.info or {}).get("content") or "").strip()
        author = (note.info or {}).get("title") or ""
        if not text and len(author) <= 40:
            continue
        unseen = bool(note.flags & HIDDEN_NOTE_FLAGS)
        on_page = note.type[1] == "FreeText" and not unseen
        report.add("high" if unseen else "info" if on_page else "medium", "hidden annotation" if unseen else "annotation",
                   f"{where}, annotation {i}", text, "", author)
    for i, field in enumerate(page.widgets() or [], 1):
        text = str(field.field_value or "").strip()
        if text and text not in ("Off", "Yes"):
            unseen = bool(field.field_display in (1, 2))
            report.add("high" if unseen else "info", "hidden form field" if unseen else "form field",
                       f"{where}, field {i}", text, "", field.field_name or "")
    report.visible.append(f"--- {where} ---\n" + _visible_text(page, hidden, pymupdf))
    return [(number, span["font"], text) for span, text in zip(readable, visible)]


def _span_text(span: dict) -> str:
    return "".join(chr(c[0]) for c in span["chars"] if c[0] > 0)


def _scan_fonts(doc, spans: list[tuple[int, str, str]], letters: glyphs.Letters, report: Report) -> None:
    """Fonts that draw something else than what programs read."""
    wrong = {font for font in letters.found if letters.wrong(font)}
    for number in sorted({number for number, font, _ in spans if font in wrong}):
        report.add("medium", "letters that look different from the stored text", f"page {number}",
                   "".join(text for n, font, text in spans if n == number and font in wrong), "or an ornate or symbol font")
    for xref in _objects(doc, "/ToUnicode"):
        kind, target = doc.xref_get_key(xref, "ToUnicode")
        if kind != "xref":
            continue
        table = _stream(doc, int(target.split()[0]))
        pieces = [re.sub(rb"\s", b"", digits) for digits in re.findall(rb"<([0-9A-Fa-f\s]{17,})>", table)]
        long = [digits[:len(digits) // 4 * 4].decode() for digits in pieces if len(digits) > 16]     # more than four characters
        text = "\n".join(bytes.fromhex(digits).decode("utf-16-be", "replace") for digits in long)
        if len(text) > LONGEST_LIGATURES:
            report.add("high", "letters that stand for longer texts", "a font", text)


def _objects(doc, word: str) -> list[int]:
    """The numbers of all objects that contain a word."""
    found = []
    for xref in range(1, doc.xref_length()):
        try:
            if word in doc.xref_object(xref, compressed=True):
                found.append(xref)
        except Exception:       # a damaged object is not used by readers either
            continue
    return found


def _stream(doc, xref: int) -> bytes:
    try:
        return doc.xref_stream(xref) or b""
    except Exception:
        return b""


def _scan_replacements(doc, shown: str, report: Report) -> None:
    """Text that programs are given in place of what a page shows."""
    seen = "".join(shown.split()).lower()
    contents = {xref: number for number, page in enumerate(doc, 1) for xref in page.get_contents()}
    sources = [(doc.xref_object(xref, compressed=True).encode("latin-1", "replace"), "the structure of the file")
               for xref in _objects(doc, "/ActualText")]
    sources += [(_stream(doc, xref), f"page {number}") for xref, number in contents.items()]
    sources += [(_stream(doc, xref), "a part used on pages") for xref in _objects(doc, "/Form") if doc.xref_is_stream(xref)]
    left = MAX_REPLACED
    found: dict[str, list[str]] = {}
    for source, where in sources:
        place = 0
        while m := ACTUAL_TEXT.search(source, place):
            text, place = _string(source, m.end(), left)      # going on behind the string keeps this linear
            left -= place - m.end()
            if len(text.strip()) > 3 and "".join(text.split()).lower() not in seen:
                found.setdefault(where, []).append(text)
            if left <= 0:
                report.add("medium", "very long replacement texts", "the file", note="only a part of them was checked")
                return _report_replacements(found, report)
    _report_replacements(found, report)


def _report_replacements(found: dict[str, list[str]], report: Report) -> None:
    for where, texts in found.items():
        text = "\n".join(texts)
        report.add("medium" if len(text) > 20 else "info", "replacement text", where, text,
                   "programs read it instead of what is shown")


def _string(data: bytes, start: int, limit: int) -> tuple[str, int]:
    """The PDF string that begins at a place, in either notation, and where it ends."""
    end = min(len(data), start + limit)
    if data[start:start + 1] == b"<":
        close = data.find(b">", start, end)
        end = close if close > 0 else end
        digits = re.sub(rb"[^0-9A-Fa-f]", b"", data[start + 1:end])
        raw = bytes.fromhex((digits + b"0" * (len(digits) % 2)).decode())
    else:
        parts, depth = [], 0
        for m in STRING_PARTS.finditer(data, start, end):
            part = m[0]
            if m[1]:
                part = bytes([int(m[1], 8) & 255])
            elif m[2]:
                part = ESCAPES.get(m[2], m[2])
            elif part in (b"(", b")"):
                depth += 1 if part == b"(" else -1
                if depth == 0:
                    end = m.end()
                    break
            parts.append(part)
        raw = b"".join(parts)[1:]
    if raw.startswith((b"\xfe\xff", b"\xff\xfe")):
        return raw.decode("utf-16", "replace"), end
    return raw[3:].decode("utf-8", "replace") if raw.startswith(b"\xef\xbb\xbf") else raw.decode("latin-1"), end


def _hidden_reasons(span: dict, page, rendered: Rendered, pymupdf) -> list[str]:
    reasons = []
    box = pymupdf.Rect(span["bbox"])
    if span.get("type") == DRAWS_NOTHING:
        reasons.append("invisible rendering mode")
    if span.get("opacity", 1) <= 0.05:
        reasons.append("transparent text")
    if span.get("size", 10) < 2:
        reasons.append(f"tiny text ({span['size']:.1f} pt)")
    if not box.intersects(page.rect):
        reasons.append("outside the page")
    if reasons:
        return reasons
    channels = rendered.channels(box)
    if channels is None:
        return ["outside the page"]
    if max(max(c) - min(c) for c in channels) < MIN_CONTRAST:
        return ["not visible on the drawn page"]
    rgb = span.get("color") or ()
    if len(rgb) == 1:
        rgb = rgb * 3
    if len(rgb) == 3 and span.get("type") == 0:
        text_colour = tuple(round(c * 255) for c in rgb)
        if colour.near(text_colour, colour.WHITE, 15):
            background = tuple(sorted(c)[len(c) // 2] for c in channels)     # most of the box is background
            if colour.near(background, text_colour, 15):
                return ["text colour matches the background"]
    return []


def _visible_text(page, hidden: dict[str, list[str]], pymupdf) -> str:
    """The text of a page with its line breaks, minus the hidden pieces."""
    # Without the flag, newer versions give the replacement text (/ActualText) and not the one on the page
    text = page.get_text(flags=pymupdf.TEXTFLAGS_TEXT | getattr(pymupdf, "TEXT_IGNORE_ACTUALTEXT", 0))
    for pieces in hidden.values():
        for piece in pieces:
            if piece.strip():
                text = text.replace(piece.strip(), "", 1)
    return invisible.strip(text).strip()
