"""Word documents (.docx, .docm, .dotx, .dotm)."""
from __future__ import annotations

import io
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile

from . import colour, invisible
from .report import Report

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
VML = "urn:schemas-microsoft-com:vml"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# "Strict" files use other namespaces for the same elements
STRICT = {
    "http://purl.oclc.org/ooxml/wordprocessingml/main": W,
    "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing": WP,
    "http://purl.oclc.org/ooxml/drawingml/main": A,
    "http://purl.oclc.org/ooxml/officeDocument/relationships": R,
    "http://purl.oclc.org/ooxml/spreadsheetml/main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "http://purl.oclc.org/ooxml/presentationml/main": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "http://purl.oclc.org/ooxml/drawingml/picture": "http://schemas.openxmlformats.org/drawingml/2006/picture",
}
MAX_UNPACKED = 500 * 1024 * 1024
EMU_PER_CM = 360000

HIGHLIGHTS = {"yellow": "FFFF00", "green": "00FF00", "cyan": "00FFFF", "magenta": "FF00FF", "blue": "0000FF",
              "red": "FF0000", "darkBlue": "000080", "darkCyan": "008080", "darkGreen": "008000",
              "darkMagenta": "800080", "darkRed": "800000", "darkYellow": "808000", "darkGray": "808080",
              "lightGray": "C0C0C0", "black": "000000", "white": "FFFFFF"}
FIELD_CODES = re.compile(
    r"\s*(ADDIN|ASK|AUTHOR|AUTONUM\w*|BIBLIOGRAPHY|CITATION|CREATEDATE|DATE|DOCPROPERTY|EMBED|EQ|FILENAME|FORM\w+|HYPERLINK"
    r"|IF|INCLUDE\w+|INDEX|LINK|MERGEFIELD|NOTEREF|NUMPAGES|NUMWORDS|PAGE|PAGEREF|PRINTDATE|QUOTE|REF|SAVEDATE|SECTION"
    r"|SECTIONPAGES|SEQ|SHAPE|STYLEREF|SYMBOL|TA|TC|TIME|TITLE|TOA|TOC|XE|=)(\s|\\|$)", re.I)
PART_LABELS = {"document": "body", "hdr": "header", "ftr": "footer", "footnotes": "footnotes", "endnotes": "endnotes",
               "comments": "comments", "glossaryDocument": "building blocks"}
LOADED_ON_OPEN = {"attachedTemplate": "template", "image": "image", "oleObject": "object", "frame": "frame",
                  "subDocument": "subdocument", "aFChunk": "imported content", "video": "video", "audio": "audio"}

# Where Office keeps the parts of a document besides word/, xl/ or ppt/, and the namespaces of the XML it writes
FOLDERS = ("[content_types].xml", "_rels/", "docprops/", "docmetadata/", "customxml/", "customui/",
           "_xmlsignatures/", "package/")
OFFICE_XML = ("{http://schemas.openxmlformats.org/", "{http://schemas.microsoft.com/", "{urn:schemas-microsoft-com:",
              "{http://purl.oclc.org/ooxml/", "{http://www.w3.org/2000/09/xmldsig#}", "{http://www.w3.org/2003/InkML}")


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def parse(xml: bytes) -> ET.Element:
    root = ET.fromstring(xml)
    for el in root.iter():
        el.tag = _transitional(el.tag)
        for key in [k for k in el.attrib if k.startswith("{http://purl.oclc.org/")]:
            el.set(_transitional(key), el.attrib.pop(key))
    return root


def xml_parts(z: zipfile.ZipFile, read=lambda z, info: parse(z.read(info))):
    """The XML parts of a package. They can have any name, so what a part begins with counts as well."""
    for info in z.infolist():
        name = info.filename.lower()
        if name.endswith(".xml"):
            yield info.filename, read(z, info)
        elif not name.endswith((".rels", ".vml", ".svg", "/")):
            with z.open(info) as f:
                if not f.read(100).lstrip(b"\xef\xbb\xbf\xff\xfe\0 \t\r\n").startswith(b"<"):
                    continue
            try:
                yield info.filename, read(z, info)
            except ET.ParseError:      # something else, such as a web page
                continue


def root_tag(z: zipfile.ZipFile, info: zipfile.ZipInfo) -> str:
    """What a part is, without reading all of it."""
    with z.open(info) as f:
        return _transitional(next(ET.iterparse(f, events=("start",)))[1].tag)


def links(z: zipfile.ZipFile, name: str) -> dict[str, tuple[str, str]]:
    """What a part refers to: the kind and the name of the other part for each id."""
    folder, _, file = name.rpartition("/")
    try:
        rels = z.read(f"{folder}/_rels/{file}.rels".lstrip("/"))
    except KeyError:
        return {}
    return {rel.get("Id") or "": ((rel.get("Type") or "").rsplit("/", 1)[-1],
                                  posixpath.normpath(posixpath.join("/", folder, rel.get("Target") or "")).lstrip("/"))
            for rel in ET.fromstring(rels) if rel.get("TargetMode") != "External"}


def _transitional(name: str) -> str:
    if isinstance(name, str) and name.startswith("{http://purl.oclc.org/"):
        ns, _, tag = name[1:].partition("}")
        return f"{{{STRICT.get(ns, ns)}}}{tag}"
    return name


def is_on(el: ET.Element | None) -> bool | None:
    """An on/off switch such as w:vanish: present means on, unless its value says otherwise."""
    return None if el is None else el.get(w("val"), "true").lower() not in ("0", "false", "off")


def _number(el: ET.Element | None) -> float | None:
    m = re.match(r"\d+(\.\d+)?", (el.get(w("val")) or "") if el is not None else "")
    return float(m.group()) if m else None


def _fill(parent: ET.Element | None) -> colour.RGB | None:
    shd = parent.find(w("shd")) if parent is not None else None
    if shd is None:
        return None
    if shd.get(w("val")) == "solid":
        return colour.from_hex(shd.get(w("color"))) or (0, 0, 0)
    return colour.from_hex(shd.get(w("fill")))


def run_props(rpr: ET.Element | None) -> dict:
    """The formatting that decides whether text can be seen. Only keys that are set are returned."""
    props: dict = {}
    if rpr is None:
        return props
    for tag in ("vanish", "specVanish", "webHidden"):
        value = is_on(rpr.find(w(tag)))
        if value is not None:
            props[tag] = value
    c = rpr.find(w("color"))
    if c is not None:
        theme = (c.get(w("themeColor")) or "").lower()
        props["colour"] = colour.WHITE if theme in ("background1", "light1") else colour.from_hex(c.get(w("val")))
    if (size := _number(rpr.find(w("sz")))) is not None:
        props["size"] = size / 2
    if (scale := _number(rpr.find(w("w")))) is not None:
        props["scale"] = scale
    if (fill := _fill(rpr)) is not None:
        props["fill"] = fill
    hl = rpr.find(w("highlight"))
    if hl is not None:
        props["highlight"] = colour.from_hex(HIGHLIGHTS.get(hl.get(w("val")) or ""))
    return props


class Styles:
    def __init__(self, root: ET.Element | None):
        self.props: dict[str, dict] = {}
        self.parent: dict[str, str | None] = {}
        self.resolved: dict[str | None, dict] = {}
        self.fills: dict[str, colour.RGB | None] = {}      # what a style puts behind its paragraphs
        self.dark_fill: set[str] = set()     # table styles with a coloured background somewhere
        self.defaults: dict = {}
        self.default_paragraph: str | None = None
        if root is None:
            return
        self.defaults = run_props(root.find(f"{w('docDefaults')}/{w('rPrDefault')}/{w('rPr')}"))
        for style in root.findall(w("style")):
            sid = style.get(w("styleId")) or ""
            based = style.find(w("basedOn"))
            self.props[sid] = run_props(style.find(w("rPr")))
            self.fills[sid] = _fill(style.find(w("pPr")))
            self.parent[sid] = based.get(w("val")) if based is not None else None
            if style.get(w("type")) == "paragraph" and style.get(w("default")) in ("1", "true", "on"):
                self.default_paragraph = sid
            fills = (_fill(tcpr) for tcpr in style.iter(w("tcPr")))
            if any(f is not None and not colour.near(f, colour.WHITE) for f in fills):
                self.dark_fill.add(sid)

    def ancestry(self, sid: str | None) -> list[str]:
        out: dict[str, None] = {}
        while sid and sid in self.props and sid not in out:
            out[sid] = None
            sid = self.parent[sid]
        return list(out)

    def resolve(self, sid: str | None) -> dict:
        """The formatting of a style including the styles it is based on."""
        if sid not in self.resolved:
            merged: dict = {}
            for s in reversed(self.ancestry(sid)):
                merged.update(self.props[s])
            self.resolved[sid] = merged
        return self.resolved[sid]


class Context:
    """Where a paragraph sits: what is behind it, and whether something around it hides it."""

    def __init__(self) -> None:
        self.background: colour.RGB | None = None
        self.unsure = ""         # why the background cannot be known for certain
        self.hidden_row = False
        self.in_box = False
        self.fallback = False    # a copy of the same content for old versions of Word

    def copy(self) -> "Context":
        new = Context()
        new.__dict__.update(self.__dict__)
        return new


def _shape_fill(shape: ET.Element) -> str:
    """'' if a drawn shape has no fill that could make white text readable."""
    if shape.tag.startswith(f"{{{VML}}}"):
        fill = colour.from_css(shape.get("fillcolor") or "")
        return "" if fill is None or colour.near(fill, colour.WHITE) else "shape"
    for child in shape:
        if child.tag.endswith("}spPr"):
            for kind in ("gradFill", "blipFill", "pattFill"):
                if child.find(f"{{{A}}}{kind}") is not None:
                    return "shape"
            solid = child.find(f"{{{A}}}solidFill")
            if solid is not None and len(solid):
                fill = colour.from_hex(solid[0].get("val"))
                pale = solid[0].get("val") in ("bg1", "lt1") if fill is None else colour.near(fill, colour.WHITE)
                return "" if pale else "shape"
        if child.tag.endswith("}style"):    # filled by the theme
            ref = child.find(f"{{{A}}}fillRef")
            if ref is not None and ref.get("idx") not in (None, "0"):
                return "shape"
    return ""


def _is_coloured(shape: ET.Element) -> bool:
    """Whether an object can make white text that lies on it readable."""
    return shape.tag.endswith(("}pic", "}imagedata")) or (
        shape.tag.endswith("}wsp") or shape.tag.startswith(f"{{{VML}}}")) and bool(_shape_fill(shape))


def paragraphs(root: ET.Element, styles: Styles, coloured: int = 0):
    """Every paragraph with its context, in document order. Text boxes come right after the paragraph they are in."""
    stack = [(root, Context())]
    while stack:
        el, ctx = stack.pop()
        if el.tag == w("p"):
            ppr = el.find(w("pPr"))
            pstyle = ppr.find(w("pStyle")) if ppr is not None else None
            sid = pstyle.get(w("val")) if pstyle is not None else styles.default_paragraph
            fill = _fill(ppr) or next((f for s in styles.ancestry(sid) if (f := styles.fills[s])), None)
            if fill is not None:
                ctx = ctx.copy()
                ctx.background, ctx.unsure = fill, ""
            yield el, ctx
        elif el.tag == w("tbl"):
            tblpr = el.find(w("tblPr"))
            style = tblpr.find(w("tblStyle")) if tblpr is not None else None
            if style is not None and styles.dark_fill & set(styles.ancestry(style.get(w("val")))):
                ctx = ctx.copy()
                ctx.unsure = "the table style has a coloured fill, so this may be readable"
        elif el.tag == w("tr"):
            trpr = el.find(w("trPr"))
            if trpr is not None and is_on(trpr.find(w("hidden"))):
                ctx = ctx.copy()
                ctx.hidden_row = True
        elif el.tag == w("tc"):
            if (fill := _fill(el.find(w("tcPr")))) is not None:
                ctx = ctx.copy()
                ctx.background, ctx.unsure = fill, ""
        elif el.tag.endswith("}wsp") or el.tag.startswith(f"{{{VML}}}"):
            ctx = ctx.copy()
            ctx.background = None
            if _shape_fill(el):
                ctx.unsure = "the shape has a coloured fill, so this may be readable"
            elif coloured:
                ctx.unsure = ctx.unsure or "another object may be behind it"
        elif el.tag == w("txbxContent"):
            ctx = ctx.copy()
            ctx.in_box = True
        elif el.tag == f"{{{MC}}}Fallback":
            ctx = ctx.copy()
            ctx.fallback = True
        stack.extend((child, ctx) for child in reversed(list(el)))


def runs(paragraph: ET.Element):
    """The runs that belong to this paragraph itself, with 'inserted' or 'deleted' for tracked changes."""
    stack = [(child, "") for child in reversed(list(paragraph))]
    while stack:
        el, change = stack.pop()
        if el.tag in (w("p"), w("pPr")):
            continue
        if el.tag == w("r"):
            yield el, change
            continue
        if el.tag in (w("ins"), w("moveTo")):
            change = change or "inserted"
        elif el.tag in (w("del"), w("moveFrom")):
            change = "deleted"
        stack.extend((child, change) for child in reversed(list(el)))


def run_text(run: ET.Element) -> str:
    out = []
    for el in run:
        if el.tag in (w("t"), w("delText"), w("instrText"), w("delInstrText")):
            out.append(el.text or "")
        elif el.tag == w("tab"):
            out.append("\t")
        elif el.tag in (w("br"), w("cr")):
            out.append("\n")
    return "".join(out)


def plain_text(root: ET.Element) -> str:
    return "".join(t.text or "" for t in root.iter(w("t")))


def hidden_reasons(props: dict, page: colour.RGB, ctx: Context) -> tuple[list[str], str]:
    """Why a run cannot be seen, and a note if that is not certain."""
    reasons, note = [], ""
    if props.get("vanish") or props.get("specVanish"):
        reasons.append("hidden font effect")
    if props.get("webHidden"):
        reasons.append("hidden in web view")
    if ctx.hidden_row:
        reasons.append("hidden table row")
    if props.get("size", 10) <= 2:
        reasons.append(f"tiny text ({props['size']:g} pt)")
    if props.get("scale", 100) <= 10:
        reasons.append(f"characters squeezed to {props['scale']:g}% width")
    own = props.get("highlight") or props.get("fill")
    if colour.near(props.get("colour"), own or ctx.background or page):
        if not reasons and not own and not ctx.background and ctx.unsure:
            note = ctx.unsure
        reasons.append("text colour matches the background")
    return reasons, note


def scan(data: bytes, report: Report) -> None:
    z = zipfile.ZipFile(io.BytesIO(data))
    if sum(i.file_size for i in z.infolist()) > MAX_UNPACKED:
        report.not_checked = "unpacks to more than 500 MB"
        return
    names = z.namelist()
    # Go by what is inside a part, not by its name: a document can call its parts anything
    parts: list[tuple[str, ET.Element]] = []
    styles, web_view = Styles(None), False
    for n, root in xml_parts(z):
        tag = root.tag.removeprefix(f"{{{W}}}")
        if tag == "styles" and "glossary" not in n:
            styles = Styles(root)
        elif tag in PART_LABELS:
            parts.append((tag, root))
        elif tag == "settings":
            view = root.find(w("view"))
            web_view = view is not None and view.get(w("val")) == "web"
        else:
            scan_custom_xml(n, root, report)
    order = list(PART_LABELS)
    parts.sort(key=lambda p: order.index(p[0]))
    body = next((root for tag, root in parts if tag == "document"), None)
    if body is None:
        report.not_checked = "no document text found in it"
        return
    background = body.find(w("background"))
    page = (colour.from_hex(background.get(w("color"))) if background is not None else None) or colour.WHITE

    coloured = sum(_is_coloured(el) for tag, root in parts if tag in ("document", "hdr", "ftr") for el in root.iter())
    totals = {tag: sum(t == tag for t, _ in parts) for tag in PART_LABELS}
    seen = dict.fromkeys(PART_LABELS, 0)
    for tag, root in parts:
        seen[tag] += 1
        where = PART_LABELS[tag] + (f" {seen[tag]}" if totals[tag] > 1 else "")
        if tag == "comments":
            for i, c in enumerate(root.findall(w("comment")), 1):
                report.add("medium", "comment", f"comment {i}", plain_text(c), "not part of the printed page",
                           c.get(w("author")) or "")
        elif tag == "glossaryDocument":
            if (text := plain_text(root)).strip():
                report.add("medium", "building block text", where, text, "not shown in the document")
        else:
            _scan_paragraphs(root, where, styles, page, report, web_view, coloured)
            scan_objects(root, where, report)
    scan_properties(z, names, report)
    scan_package(z, names, report)


def other_files(z: zipfile.ZipFile, folder: str = "word/") -> list[zipfile.ZipInfo]:
    """Files in the package that are not part of the document, so that scan() says nothing about them."""
    return [i for i in z.infolist() if not i.is_dir() and not _is_part(z, i, folder)]


def _is_part(z: zipfile.ZipFile, info: zipfile.ZipInfo, folder: str) -> bool:
    """Goes by the content as well: a web page does not become part of a document by being put into word/."""
    name = info.filename.lower()
    if info.flag_bits & 1:      # password protected
        return False
    root = ""
    if is_xml := name.endswith((".xml", ".rels", ".psmdcp", ".svg")):
        try:
            root = root_tag(z, info)
        except (ET.ParseError, StopIteration):
            return False
        if root.removeprefix(f"{{{W}}}") in (*PART_LABELS, "styles"):
            return True
    if not name.startswith((folder, *FOLDERS)):
        return False
    if "/embeddings/" in name or is_xml and name.startswith("customxml/") and "props" not in name:
        return True             # scan() reports these itself
    if is_xml:
        return root.startswith(OFFICE_XML) or "/media/" in name and root == "{http://www.w3.org/2000/svg}svg"
    with z.open(info) as f:
        start = f.read(8192)
    if name.endswith(".vml") and b"urn:schemas-microsoft-com:vml" in start:     # old drawings, often not valid XML
        return True
    can_be_scanned = b"\0" not in start or start.startswith((b"PK\x03\x04", b"%PDF-", b"\xff\xfe", b"\xfe\xff"))
    return not start or not can_be_scanned      # pictures, fonts, macros and the like


def _scan_paragraphs(root: ET.Element, part: str, styles: Styles, page: colour.RGB, report: Report, web_view: bool,
                     coloured: int) -> None:
    found: set[tuple[str, str]] = set()
    for number, (p, ctx) in enumerate(paragraphs(root, styles, coloured), 1):
        where = f"{part}, paragraph {number}" + (" (text box)" if ctx.in_box else "")
        ppr = p.find(w("pPr"))
        pstyle = ppr.find(w("pStyle")) if ppr is not None else None
        paragraph_style = styles.resolve(pstyle.get(w("val")) if pstyle is not None else styles.default_paragraph)
        groups: list[list] = []      # [reasons, note, texts]
        current, visible = None, []
        for run, change in runs(p):
            text = run_text(run)
            if not text:
                continue
            rpr = run.find(w("rPr"))
            rstyle = rpr.find(w("rStyle")) if rpr is not None else None
            run_style = styles.resolve(rstyle.get(w("val")) if rstyle is not None else None)
            props = {**styles.defaults, **paragraph_style, **run_style, **run_props(rpr)}
            props["webHidden"] = web_view and props.get("webHidden")     # Word marks every page number in a table of contents
            reasons, note = hidden_reasons(props, page, ctx)
            if change == "deleted":
                reasons, note = [*reasons, "deleted text kept by tracked changes"], ""
            if any(el.tag in (w("instrText"), w("delInstrText")) for el in run):
                reasons, note = ["field code"], ""
            if reasons:
                key = ", ".join(reasons)
                if current is None or current[:2] != [key, note]:
                    current = [key, note, []]
                    groups.append(current)
                current[2].append(text)
            if not reasons or note:
                if not reasons:
                    current = None
                visible.append(text)
                if change == "inserted":
                    report.add("info", "tracked insertion", where, text, "not accepted yet")
        for key, note, texts in groups:
            text = "".join(texts)
            if not text.strip() and not invisible.count(text):
                continue
            if ctx.fallback and (key, text) in found:
                continue
            found.add((key, text))
            level = "medium" if note else "high"
            if key == "field code":
                level = "info" if FIELD_CODES.match(text) else "medium"
            report.add(level, key, where, text, note)
        text = "".join(visible)
        if not ctx.fallback:
            report.add_invisible(text, where)
            if (clean := invisible.strip(text)).strip():
                report.visible.append(clean)


def scan_objects(root: ET.Element, part: str, report: Report) -> None:
    number = 0
    for el in root.iter():
        if el.tag.endswith(("}docPr", "}cNvPr")):
            for attr in ("descr", "title"):
                if (text := el.get(attr) or "").strip():
                    report.add("medium" if len(text) > 300 else "info", "alternative text", f"{part}, picture or shape",
                               text, "only shown on request", el.get("name") or "")
        if el.tag != f"{{{WP}}}anchor":
            continue
        number += 1
        for axis, name in (("positionH", "horizontal"), ("positionV", "vertical")):
            offset = el.find(f"{{{WP}}}{axis}/{{{WP}}}posOffset")
            if offset is None or not re.fullmatch(r"-?\d+", (offset.text or "").strip()):
                continue
            cm = int(offset.text or 0) / EMU_PER_CM
            if cm < -2.5 or cm > 55:
                text = plain_text(el)
                report.add("high" if text.strip() else "medium", "object placed off the page",
                           f"{part}, floating object {number}, {name} offset {cm:.1f} cm", text)


def scan_custom_xml(name: str, root: ET.Element, report: Report) -> None:
    if name.lower().startswith("customxml/") and "props" not in name.lower():
        if text := " ".join("".join(root.itertext()).split()):
            report.add("medium" if len(text) > 200 else "info", "custom XML data", "not shown in the document", text)


def scan_properties(z: zipfile.ZipFile, names: list[str], report: Report) -> None:
    limits = {"title": 150, "subject": 80, "keywords": 80, "description": 80, "category": 80, "contentStatus": 80,
              "Manager": 80, "HyperlinkBase": 80}
    for n in ("docProps/core.xml", "docProps/app.xml"):
        if n not in names:
            continue
        for el in ET.fromstring(z.read(n)).iter():
            tag, text = el.tag.split("}")[-1], (el.text or "").strip()
            if text and tag in limits:
                report.add("medium" if len(text) > limits[tag] else "info", "document property", tag, text)
            elif len(text) > 80:
                parent_is_list = tag == "lpstr"    # headings copied from the document by Word
                if not parent_is_list:
                    report.add("medium", "document property", "a field that is normally short", text)
    if "docProps/custom.xml" in names:
        for i, prop in enumerate(ET.fromstring(z.read("docProps/custom.xml")), 1):
            text = "".join(prop.itertext()).strip()
            label = prop.get("name") or ""
            if text or len(label) > 40:
                report.add("medium" if is_long_property(label, text) else "info", "custom document property",
                           f"property {i}", text, "", label)


def is_long_property(name: str, value: str) -> bool:
    """Whether a custom property is worth a look. The labels that companies use to classify files have long names."""
    return len(value) > 40 or len(name) > 40 and not re.fullmatch(r"MSIP_Label_[0-9a-f-]{36}_\w{1,20}", name)


def scan_package(z: zipfile.ZipFile, names: list[str], report: Report) -> None:
    low = [n.lower() for n in names]
    if any("vbaproject" in n for n in low):
        report.add("high", "macros (VBA)", "the file", note="do not enable them; their text was not checked")
    if embedded := sum("/embeddings/" in n for n in low):
        report.add("medium", "embedded files", f"{embedded} in the file", note="check them separately")
    if pictures := sum("/media/" in n for n in low):
        report.add("info", "pictures", f"{pictures} in the file", note="text inside pictures is not checked")
    for n in names:
        if not n.endswith(".rels"):
            continue
        for rel in ET.fromstring(z.read(n)):
            kind = (rel.get("Type") or "").rsplit("/", 1)[-1]
            if kind == "aFChunk":
                report.add("medium", "imported content", "another file that Word merges into the text", note="check it separately")
            elif rel.get("TargetMode") == "External" and kind != "hyperlink":
                report.add("medium", "external reference", LOADED_ON_OPEN.get(kind, "other"),
                           "", "may load content from elsewhere when opened", rel.get("Target") or "")
