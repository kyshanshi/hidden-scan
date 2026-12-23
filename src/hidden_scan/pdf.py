"""PDF files.

Extracted text is compared with what the page looks like when it is drawn. That finds text in any colour
that blends into its background, and leaves white text on a dark slide alone.
"""
from __future__ import annotations

from . import colour, invisible
from .report import Report

MAX_SIDE = 2400         # pixels; keeps huge posters from using up the memory
MIN_CONTRAST = 24       # of 255: text whose surroundings vary less than this cannot be read
DRAWS_NOTHING = 3       # text rendering mode that draws nothing
LIMITS = {"title": 150, "author": 150, "subject": 80, "keywords": 80, "creator": 80, "producer": 80}
HIDDEN_NOTE_FLAGS = 2 | 32     # annotation flags: hidden, no view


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
        for number, page in enumerate(doc, 1):
            _scan_page(page, number, report, pymupdf)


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


def _scan_page(page, number: int, report: Report, pymupdf) -> None:
    where = f"page {number}"
    page.set_rotation(0)        # so that text positions and pixels use the same axes
    has_pictures = bool(page.get_images())
    rendered = Rendered(page, pymupdf)
    visible: list[str] = []
    hidden: dict[str, list[str]] = {}
    for span in page.get_texttrace():
        text = "".join(chr(c[0]) for c in span["chars"] if c[0] > 0)
        if not text.strip() and not invisible.count(text):
            continue
        reasons = _hidden_reasons(span, page, rendered, pymupdf)
        if reasons:
            hidden.setdefault(", ".join(reasons), []).append(text)
        else:
            visible.append(text)
    for reason, texts in hidden.items():
        scanned = has_pictures and reason.startswith("invisible rendering mode")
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
    report.visible.append(f"--- {where} ---\n" + _visible_text(page, hidden))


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


def _visible_text(page, hidden: dict[str, list[str]]) -> str:
    """The text of a page with its line breaks, minus the hidden pieces."""
    text = page.get_text()
    for pieces in hidden.values():
        for piece in pieces:
            if piece.strip():
                text = text.replace(piece.strip(), "", 1)
    return invisible.strip(text).strip()
