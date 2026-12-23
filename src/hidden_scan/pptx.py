"""Checks PowerPoint presentations."""
from __future__ import annotations

import colorsys
import io
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

from . import colour, docx, invisible
from .report import Report

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A, MC, R = docx.A, docx.MC, docx.R
NONE, UNKNOWN = "none", "unknown"    # a fill that lets the background through, and one that is not a single colour
FILLS = {"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"}
PLAIN_TABLES = {"{2D5ABB26-0587-4C30-8999-92F81FD0307C}", "{5940675A-B579-460E-94D1-54222C63F5DA}"}
MAX_COMPARED = 200                   # objects on a slide that are compared with each text, the largest ones first
Rect = tuple[float, float, float, float]
Paint = colour.RGB | str | None      # None: not set here


def p(tag: str) -> str:
    return f"{{{P}}}{tag}"


def a(tag: str) -> str:
    return f"{{{A}}}{tag}"


SHAPES = f"{p('cSld')}/{p('spTree')}"


def _local(el: ET.Element) -> str:
    return el.tag.rsplit("}", 1)[-1]


def _int(value: str | None, default: int = 0) -> int:
    try:
        return int(value or "")
    except ValueError:
        return default


def _share(value: str | None) -> float:
    """A percentage: "50%" in strict files, 50000 in all others."""
    try:
        return float(value[:-1]) / 100 if value and value.endswith("%") else int(value or 100_000) / 100_000
    except ValueError:
        return 1


def _is_true(value: str | None) -> bool:
    return value in ("1", "true")


def _pair(el: ET.Element | None, first: str, second: str) -> tuple[int, int]:
    return (_int(el.get(first)), _int(el.get(second))) if el is not None else (0, 0)


# ---------------------------------------------------------------- The parts of the file

class Package:
    def __init__(self, z: zipfile.ZipFile):
        self.z = z
        self.parts = dict(docx.xml_parts(z))

    def links(self, name: str) -> dict[str, tuple[str, str]]:
        return docx.links(self.z, name)

    def linked(self, name: str, kind: str) -> str:
        return next((target for k, target in self.links(name).values() if k == kind and target in self.parts), "")


class Look:
    """Where the objects on a slide, layout or master take their colours, positions and text sizes from."""

    def __init__(self, root: ET.Element, theme: ET.Element | None = None, layout: ET.Element | None = None,
                 master: ET.Element | None = None, default_text: ET.Element | None = None):
        self.root, self.layout, self.master, self.default_text = root, layout, master, default_text
        self.colours: dict[str, colour.RGB] = {}
        self.solid_backgrounds: list[bool] = []
        if theme is not None:
            for el in theme.iterfind(f"{a('themeElements')}/{a('clrScheme')}/*"):
                if rgb := self.colour(el)[0]:
                    self.colours[_local(el)] = rgb
            fills = theme.find(f"{a('themeElements')}/{a('fmtScheme')}/{a('bgFillStyleLst')}")
            self.solid_backgrounds = [_local(el) == "solidFill" for el in fills] if fills is not None else []
        meaning = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
        for source in (master, layout, root):
            if source is not None:
                meaning.update(_colour_map(source))
        self.colours.update({k: self.colours[v] for k, v in meaning.items() if v in self.colours})
        self.models = [_placeholders(source) for source in (layout, master)]

    @classmethod
    def of(cls, package: Package, name: str, default_text: ET.Element | None) -> Look:
        """The look of a slide, layout or master of a presentation."""
        root, layout, master = package.parts[name], "", ""
        if root.tag == p("sld"):
            name = layout = package.linked(name, "slideLayout")
        if root.tag != p("sldMaster"):
            name = master = package.linked(name, "slideMaster") if name else ""
        theme = package.linked(name, "theme") if name else ""
        return cls(root, *(package.parts.get(n) for n in (theme, layout, master)), default_text)

    def colour(self, parent: ET.Element | None) -> tuple[colour.RGB | None, float]:
        """The colour named inside an element such as <a:solidFill>, and how opaque it is."""
        el = next(iter(parent), None) if parent is not None else None
        if el is None:
            return None, 1
        kind, value, rgb = _local(el), el.get("val") or "", None
        if kind == "srgbClr":
            rgb = colour.from_hex(value)
        elif kind == "sysClr":
            rgb = colour.from_hex(el.get("lastClr")) or {"window": colour.WHITE, "windowText": (0, 0, 0)}.get(value)
        elif kind == "schemeClr":
            rgb = self.colours.get(value)
        elif kind == "prstClr":
            rgb = colour.from_css(value)
        opacity = 1.0
        for change in el:
            amount = _share(change.get("val"))
            if _local(change) == "alpha":
                opacity = amount
            elif rgb:
                rgb = _changed(rgb, _local(change), amount)
        return rgb, opacity

    def paint(self, parent: ET.Element | None) -> Paint:
        """The fill set on an element."""
        fill = next((el for el in parent if _local(el) in FILLS), None) if parent is not None else None
        if fill is None:
            return None
        if _local(fill) != "solidFill":
            return NONE if _local(fill) == "noFill" else UNKNOWN
        rgb, opacity = self.colour(fill)
        return NONE if opacity <= 0.1 else UNKNOWN if rgb is None or opacity < 0.5 else rgb

    def background(self) -> colour.RGB | str:
        for root in (self.root, self.layout, self.master):
            bg = root.find(f"{p('cSld')}/{p('bg')}") if root is not None else None
            if bg is None or not len(bg):
                continue
            if _local(bg[0]) == "bgPr":
                paint = self.paint(bg[0])
                return UNKNOWN if paint in (None, NONE) else paint
            index = _int(bg[0].get("idx")) - 1001       # a background of the theme, in the colour given here
            if 0 <= index < len(self.solid_backgrounds) and self.solid_backgrounds[index]:
                return self.colour(bg[0])[0] or UNKNOWN
            return UNKNOWN
        return colour.WHITE


def _colour_map(root: ET.Element) -> dict[str, str]:
    """Which colours of the theme the names such as bg1 and tx1 stand for."""
    el = root.find(p("clrMap"))
    if el is None:
        el = root.find(f"{p('clrMapOvr')}/{a('overrideClrMapping')}")
    return dict(el.attrib) if el is not None else {}


def _changed(rgb: colour.RGB, kind: str, amount: float) -> colour.RGB:
    if kind in ("tint", "shade"):
        end = 255 if kind == "tint" else 0
        values = [c * amount + end * (1 - amount) for c in rgb]
    elif kind in ("lumMod", "lumOff"):
        h, l, s = colorsys.rgb_to_hls(*(c / 255 for c in rgb))
        l = l * amount if kind == "lumMod" else l + amount
        values = [c * 255 for c in colorsys.hls_to_rgb(h, min(1, max(0, l)), s)]
    else:
        return rgb
    return tuple(round(min(255, max(0, c))) for c in values)  # type: ignore[return-value]


# ---------------------------------------------------------------- The objects on a slide

@dataclass(eq=False)
class Item:
    el: ET.Element
    level: int                        # its place from the back to the front
    own: bool                         # False: it belongs to the layout or master
    hidden: bool
    rect: Rect | None
    paint: Paint
    models: list[ET.Element]          # the object itself, then the placeholders it takes its looks from
    looks: dict[int, tuple] = field(default_factory=dict)

    @property
    def area(self) -> float:
        return (self.rect[2] - self.rect[0]) * (self.rect[3] - self.rect[1]) if self.rect else 0

    def covers(self, other: Rect, share: float) -> bool:
        if not self.rect:
            return False
        width = min(self.rect[2], other[2]) - max(self.rect[0], other[0])
        height = min(self.rect[3], other[3]) - max(self.rect[1], other[1])
        return width > 0 and height > 0 and width * height >= share * (other[2] - other[0]) * (other[3] - other[1])


def _objects(tree: ET.Element, scale=(1.0, 1.0), shift=(0.0, 0.0), hidden: bool = False):
    """Every object in a shape tree, how its group moves it, and whether it or its group is hidden."""
    for el in tree:
        kind = _local(el)
        if kind == "AlternateContent":
            if (choice := el.find(f"{{{MC}}}Choice")) is not None:
                yield from _objects(choice, scale, shift, hidden)
        elif kind in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp", "contentPart"):
            props = next(iter(el[0]), None) if len(el) else None
            gone = hidden or props is not None and _is_true(props.get("hidden"))
            if kind != "grpSp":
                yield el, scale, shift, gone
                continue
            xfrm = el.find(f"{p('grpSpPr')}/{a('xfrm')}")
            x = y = cx = cy = 0
            sx = sy = 1.0
            if xfrm is not None:
                (x, y), (w, h) = _pair(xfrm.find(a("off")), "x", "y"), _pair(xfrm.find(a("ext")), "cx", "cy")
                (cx, cy), (cw, ch) = _pair(xfrm.find(a("chOff")), "x", "y"), _pair(xfrm.find(a("chExt")), "cx", "cy")
                sx, sy = (w / cw if w and cw else 1), (h / ch if h and ch else 1)
            yield from _objects(el, (scale[0] * sx, scale[1] * sy),
                                (shift[0] + scale[0] * (x - cx * sx), shift[1] + scale[1] * (y - cy * sy)), gone)


def _placeholder(el: ET.Element) -> ET.Element | None:
    return el[0].find(f"{p('nvPr')}/{p('ph')}") if len(el) else None


def _purpose(ph: ET.Element) -> str:
    kind = ph.get("type") or "obj"
    return {"ctrTitle": "title", "subTitle": "body", "obj": "body"}.get(kind, kind)


def _placeholders(root: ET.Element | None) -> dict[str, ET.Element]:
    """The placeholders of a layout or master by index and by purpose."""
    found: dict[str, ET.Element] = {}
    tree = root.find(SHAPES) if root is not None else None
    for el in tree if tree is not None else ():
        if _local(el) in ("sp", "pic") and (ph := _placeholder(el)) is not None:
            found.setdefault(_purpose(ph), el)
            if ph.get("idx"):
                found.setdefault(f"#{ph.get('idx')}", el)
    return found


def _items(look: Look) -> list[Item]:
    """The objects of a slide from back to front, those of its layout and master included."""
    items: list[Item] = []
    behind = []
    if look.root.get("showMasterSp") not in ("0", "false"):
        behind = [look.layout]
        if look.layout is None or look.layout.get("showMasterSp") not in ("0", "false"):
            behind.insert(0, look.master)
    for source in (*behind, look.root):
        tree = source.find(SHAPES) if source is not None else None
        own = source is look.root
        for el, scale, shift, hidden in _objects(tree) if tree is not None else ():
            ph = _placeholder(el)
            if not own and (ph is not None or hidden):
                continue
            models = [el]
            if own and ph is not None:
                in_layout, in_master = look.models
                models += [m for m in (in_layout.get(f"#{ph.get('idx')}") if ph.get("idx") else in_layout.get(_purpose(ph)),
                                       in_master.get(_purpose(ph))) if m is not None]
            items.append(Item(el, len(items), own, hidden, _position(models, scale, shift), _object_paint(models, look), models))
    return items


def _position(models: list[ET.Element], scale, shift) -> Rect | None:
    for m in models:
        xfrm = m.find(f"{p('spPr')}/{a('xfrm')}")
        if xfrm is None:
            xfrm = m.find(p("xfrm"))
        if xfrm is not None:
            break
    else:
        return None
    (x, y), (w, h) = _pair(xfrm.find(a("off")), "x", "y"), _pair(xfrm.find(a("ext")), "cx", "cy")
    if 45 <= _int(xfrm.get("rot")) / 60_000 % 180 < 135:       # turned on its side, around its centre
        x, y, w, h = x + (w - h) / 2, y + (h - w) / 2, h, w
    left, top = x * scale[0] + shift[0], y * scale[1] + shift[1]
    return left, top, left + w * scale[0], top + h * scale[1]


def _object_paint(models: list[ET.Element], look: Look) -> Paint:
    kind = _local(models[0])
    if kind != "sp":
        return NONE if kind == "cxnSp" else UNKNOWN
    for m in models:
        if (paint := look.paint(m.find(p("spPr")))) is not None:
            return paint
        ref = m.find(f"{p('style')}/{a('fillRef')}")
        if ref is not None and _int(ref.get("idx")):
            return look.colour(ref)[0] or UNKNOWN
    return None


# ---------------------------------------------------------------- The text in them

def _text(el: ET.Element) -> str:
    """The text in an element, one line per paragraph."""
    lines = []
    for para in el.iter(a("p")):
        line = "".join((t.text or "") if _local(t) == "t" else "\n" for t in para.iter() if _local(t) in ("t", "br"))
        if line.strip() or invisible.count(line):
            lines.append(line)
    return "\n".join(lines)


def _inherited(item: Item, level: int, look: Look) -> tuple[Paint, float]:
    """The colour and size of text that sets neither itself."""
    if level in item.looks:
        return item.looks[level]
    name = f"lvl{level + 1}pPr/{a('defRPr')}"
    sources = []
    for m in item.models:
        sources.append(m.find(f"{p('txBody')}/{a('lstStyle')}/{{{A}}}{name}"))
        if (font := m.find(f"{p('style')}/{a('fontRef')}")) is not None:
            sources.append(font)
    ph = _placeholder(item.el)
    style = {"title": "titleStyle", "body": "bodyStyle"}.get(_purpose(ph) if ph is not None else "", "otherStyle")
    master = look.master if look.master is not None else look.root
    sources.append(master.find(f"{p('txStyles')}/{p(style)}/{{{A}}}{name}"))
    if look.default_text is not None:
        sources.append(look.default_text.find(f"{{{A}}}{name}"))
    paint, size = None, 0
    for s in sources:
        if s is None:
            continue
        size = size or _int(s.get("sz"))
        if paint is None:
            paint = look.colour(s)[0] if s.tag == a("fontRef") else look.paint(s)
    item.looks[level] = result = (paint or look.colours.get("tx1") or (0, 0, 0), (size or 1800) / 100)
    return result


def _reasons(rpr: ET.Element | None, inherited: tuple[Paint, float], behind: colour.RGB | str, shrink: float,
             look: Look) -> list[str]:
    """Why a piece of text cannot be seen."""
    paint, size = inherited
    ground = behind
    if rpr is not None:
        size = _int(rpr.get("sz")) / 100 or size
        own = look.paint(rpr)
        if any(_local(el) == "hlinkClick" for el in rpr) and not any(_local(el) == "hlinkClr" for el in rpr.iter()):
            own = look.colours.get("hlink") or UNKNOWN       # links have their own colour, whatever the text says
        paint = own or paint
        if paint == NONE and look.paint(rpr.find(a("ln"))) not in (None, NONE):
            paint = UNKNOWN                                  # only the outline of the letters is drawn
        ground = look.colour(rpr.find(a("highlight")))[0] or behind
    reasons = []
    if size * shrink <= 2:
        reasons.append(f"tiny text ({size * shrink:g} pt)")
    if paint == NONE:
        reasons.append("transparent text")
    elif UNKNOWN not in (paint, ground) and colour.near(paint, ground):
        reasons.append("text colour matches the background")
    return reasons


def _scan_text(body: ET.Element, where: str, item: Item, look: Look, behind, report: Report, note: str = "",
               own_colour: bool = True, unsure: str = "") -> None:
    fit = body.find(f"{a('bodyPr')}/{a('normAutofit')}")
    shrink = _share(fit.get("fontScale")) if fit is not None else 1
    for para in body.iter(a("p")):
        ppr = para.find(a("pPr"))
        paint, size = _inherited(item, _int(ppr.get("lvl")) if ppr is not None else 0, look)
        groups: list[list] = []
        current, visible = None, []
        for run in para:
            if _local(run) == "AlternateContent":
                run = run.find(f"{{{MC}}}Choice")
            if run is None or run.tag == a("br"):
                visible.append("\n")
                continue
            text = "".join(t.text or "" for t in run.iter() if _local(t) == "t")
            if not text:
                continue
            rpr = next(run.iter(a("rPr")), None)
            if reasons := _reasons(rpr, (paint if own_colour else UNKNOWN, size), behind, shrink, look):
                key = ", ".join(reasons)
                if current is None or current[0] != key:
                    current = [key, []]
                    groups.append(current)
                current[1].append(text)
            else:
                current = None
                visible.append(text)
        for key, texts in groups:
            if (text := "".join(texts)).strip() or invisible.count(text):
                doubt = unsure if key == "text colour matches the background" else ""
                report.add("medium" if doubt else "high", key, where, text, doubt)
        text = "".join(visible)
        report.add_invisible(text, where)
        if (clean := invisible.strip(text)).strip():
            if note:
                report.add("medium", note, where, text, "it may be part of an animation")
            report.visible.append(clean)


def scan_slide(look: Look, slide: str, size: tuple[int, int] | None, report: Report, unsure: str = "") -> None:
    """Checks the objects on a slide, or on a sheet of a workbook, which has no size. `unsure` tells why the background
    may be another one."""
    items = _items(look)
    page = look.background()
    solid = sorted((i for i in items if i.paint not in (None, NONE) and not i.hidden and i.rect),
                   key=lambda i: i.area, reverse=True)[:MAX_COMPARED]
    for number, item in enumerate((i for i in items if i.own), 1):
        where, rect = f"{slide}, object {number}", item.rect
        text = _text(item.el)
        graphic = _local(item.el) == "graphicFrame"        # the text of charts and diagrams is stored elsewhere
        doubt = ""
        if look.root.tag != p("sld") and _placeholder(item.el) is not None:
            for line in text.split("\n"):                  # prompts such as "Click to add text"
                if len(line) > 200:
                    report.add("medium", "long text in a placeholder of a layout", where, line, "not shown on the slides")
                report.add_invisible(line, where)
            continue
        away = size and rect and (rect[2] <= 0 or rect[3] <= 0 or rect[0] >= size[0] or rect[1] >= size[1])
        if (item.hidden or away) and (text or graphic):
            report.add("high" if text else "medium", "hidden object" if item.hidden else "object placed off the slide",
                       where, text, "" if text else "a chart, diagram or the like")
        if item.hidden or away or not text:
            continue
        behind, note = item.paint, ""
        if behind in (None, NONE):
            below = [i for i in solid if i.level < item.level and rect and i.covers(rect, 0.5)]
            behind, doubt = (max(below, key=lambda i: i.level).paint, "") if below else (page, unsure)
        if rect and any(i.level > item.level and i.covers(rect, 0.99) for i in solid):
            note = "text covered by another object"
        table = item.el.find(f"{a('graphic')}/{a('graphicData')}/{a('tbl')}")
        if table is None:
            if (body := item.el.find(p("txBody"))) is not None:
                _scan_text(body, where, item, look, behind, report, note, unsure=doubt)
            continue
        style = table.findtext(f"{a('tblPr')}/{a('tableStyleId')}")
        plain = not style or style in PLAIN_TABLES
        for cell in table.iter(a("tc")):
            body = cell.find(a("txBody"))
            if body is None:
                continue
            if _is_true(cell.get("hMerge")) or _is_true(cell.get("vMerge")):
                if merged := _text(body):
                    report.add("high", "table cell that another cell covers", where, merged)
                continue
            fill = look.paint(cell.find(a("tcPr")))
            if fill in (None, NONE):
                fill = page if plain else UNKNOWN
            _scan_text(body, where, item, look, fill, report, note, own_colour=plain)
    _scan_alternatives(look.root, slide, report)


def _scan_alternatives(root: ET.Element, slide: str, report: Report) -> None:
    """Newer kinds of objects come with a substitute for old programs."""
    for el in root.iter(f"{{{MC}}}AlternateContent"):
        shown = {line.strip() for c in el.iterfind(f"{{{MC}}}Choice") for line in _text(c).split("\n")}
        for other in el.iterfind(f"{{{MC}}}Fallback"):
            lines = [line for line in _text(other).split("\n") if line.strip() not in shown]
            if text := "\n".join(line for line in lines if line.strip()):
                report.add("medium", "substitute for an object", slide, text, "only shown by programs that do not know the original")


def scan(data: bytes, report: Report) -> None:
    z = zipfile.ZipFile(io.BytesIO(data))
    if sum(i.file_size for i in z.infolist()) > docx.MAX_UNPACKED:
        report.not_checked = "unpacks to more than 500 MB"
        return
    package = Package(z)
    main = next((n for n, root in package.parts.items() if root.tag == p("presentation")), "")
    if not main:
        report.not_checked = "no presentation found in it"
        return
    root = package.parts[main]
    size = _pair(root.find(p("sldSz")), "cx", "cy")
    size = size if all(size) else (12_192_000, 6_858_000)
    default_text = root.find(p("defaultTextStyle"))
    links = package.links(main)
    shown = [links.get(el.get(f"{{{R}}}id") or "", ("", ""))[1] for el in root.iterfind(f"{p('sldIdLst')}/{p('sldId')}")]
    if any(package.parts.get(name) is None or package.parts[name].tag != p("sld") for name in shown):
        report.not_checked = "a slide could not be found in it"
        return

    labels = {name: f"slide {n}" for n, name in enumerate(shown, 1)}
    numbers: dict[str, int] = {}
    for name, part in package.parts.items():       # what is left over after the slides that are shown
        kind = {p("sld"): "unused slide", p("sldLayout"): "layout", p("sldMaster"): "master"}.get(part.tag)
        if kind and name not in labels:
            numbers[kind] = numbers.get(kind, 0) + 1
            labels[name] = f"{kind} {numbers[kind]}"
    for name, label in labels.items():
        part = package.parts[name]
        before = len(report.visible)
        unseen = part.tag == p("sld") and (name not in shown or part.get("show") in ("0", "false"))
        if unseen and (text := _text(part)):
            if name in shown:
                report.add("medium", "hidden slide", label, text, "skipped during the presentation")
            else:
                report.add("high", "slide that is not part of the presentation", label, text)
        scan_slide(Look.of(package, name, default_text), label, size, report)
        docx.scan_objects(part, label, report)
        for link in part.iter():
            if _local(link) in ("hlinkClick", "hlinkHover", "hlinkMouseOver") and len(tip := link.get("tooltip") or "") > 100:
                report.add("medium", "long tooltip of a link", label, tip)
        if unseen or part.tag != p("sld"):
            del report.visible[before:]
    notes = {package.linked(name, "notesSlide"): labels[name] for name in shown}
    notes |= {name: "a slide that is not shown" for name, part in package.parts.items() if part.tag == p("notes") and name not in notes}
    for name, label in notes.items():
        if name:
            _scan_notes(package.parts[name], label, report)
    for name, part in package.parts.items():
        if part.tag == p("tagLst"):
            if text := " ".join(el.get("val") or "" for el in part.iter(p("tag"))).strip():
                report.add("info", "data stored by an add-in", "not shown in the presentation", text)
        elif _local(part) == "cmLst":
            _scan_comments(part, report)
        elif _local(part) in ("dataModel", "chartSpace"):
            where = "a diagram" if _local(part) == "dataModel" else "a chart"
            for t in part.iter():
                if _local(t) in ("t", "v") and (text := t.text or "").strip():
                    report.add_invisible(text, where)
                    if _local(t) == "t":
                        report.visible.append(invisible.strip(text))
        else:
            docx.scan_custom_xml(name, part, report)
    docx.scan_properties(z, z.namelist(), report)
    docx.scan_package(z, z.namelist(), report)


def _scan_notes(root: ET.Element, slide: str, report: Report) -> None:
    lines = []
    for el in root.iter(p("sp")):
        ph = _placeholder(el)
        if ph is None or ph.get("type") not in ("sldNum", "sldImg", "hdr", "ftr", "dt"):
            lines.append(_text(el))
    if text := "\n".join(line for line in lines if line):
        report.add("medium", "speaker notes", slide, text, "not shown during the presentation")


def _scan_comments(root: ET.Element, report: Report) -> None:
    for number, el in enumerate((el for el in root.iter() if _local(el) in ("cm", "reply")), 1):
        body = next((c for c in el if _local(c) in ("text", "txBody")), None)
        if body is not None and (text := (body.text or "").strip() or _text(body)):
            report.add("medium", "comment", f"comment {number}", text, "not part of the slides")
