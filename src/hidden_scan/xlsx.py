"""Checks Excel workbooks."""
from __future__ import annotations

import bisect
import colorsys
import io
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime, timedelta

from . import colour, docx, invisible, pptx
from .pptx import NONE, UNKNOWN
from .report import Report

DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
MAX_MATCHES = 5_000_000       # rows looked at to find the cells of merged areas, tables and rules
FAR_ROWS, FAR_COLUMNS = 200, 50
THEME = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
PALETTE = ("000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 "
           "9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF "
           "00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 "
           "003366 339966 003300 333300 993300 993366 333399 333333").split()
Area = tuple[int, int, int, int]      # first row, first column, last row, last column


def _local(el: ET.Element) -> str:
    return el.tag.rsplit("}", 1)[-1]


def _child(el: ET.Element | None, name: str) -> ET.Element | None:
    return next((c for c in el if _local(c) == name), None) if el is not None else None


def _children(el: ET.Element | None, *path: str) -> list[ET.Element]:
    for name in path[:-1]:
        el = _child(el, name)
    return [c for c in el if _local(c) == path[-1]] if el is not None else []


def _number(value: str | None, default: float = 0) -> float:
    try:
        return float(value or "")
    except ValueError:
        return default


def _index(value: str | None) -> int:
    return int(value) if value and value.isascii() and value.isdigit() else 0


def _is_true(value: str | None) -> bool:
    return value in ("1", "true")


def _strings(el: ET.Element) -> list[tuple[ET.Element | None, str]]:
    """The pieces of text in a cell with their own formatting. Leaves out the reading aids (rPh)."""
    pieces = []
    for child in el:
        if _local(child) == "t":
            pieces.append((None, child.text or ""))
        elif _local(child) == "r":
            pieces.append((_child(child, "rPr"), "".join(t.text or "" for t in _children(child, "t"))))
    return pieces


# ---------------------------------------------------------------- Cells and areas

def _position(ref: str | None) -> tuple[int, int] | None:
    m = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d{1,7})", ref or "")
    return (int(m[2]), _column(m[1])) if m else None


def _column(letters: str) -> int:
    n = 0
    for c in letters:
        n = n * 26 + ord(c) - 64
    return n


def _name(row: int, column: int) -> str:
    letters = ""
    while column:
        column, rest = divmod(column - 1, 26)
        letters = chr(65 + rest) + letters
    return f"{letters}{row}"


def _areas(refs: str | None) -> list[Area]:
    found = []
    for ref in (refs or "").split():
        first, _, last = ref.partition(":")
        a, b = _position(first), _position(last or first)
        if a and b:
            found.append((min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1])))
    return found


@dataclass
class Cell:
    row: int
    column: int
    style: int
    pieces: list[tuple[ET.Element | None, str]]
    is_text: bool

    @property
    def text(self) -> str:
        return "".join(text for _, text in self.pieces)


class TooMuch(Exception):
    pass


class Grid:
    """The cells of a sheet that contain something, found by their position."""

    def __init__(self, cells: list[Cell]):
        self.rows: dict[int, dict[int, Cell]] = {}
        for c in cells:
            self.rows.setdefault(c.row, {})[c.column] = c
        self.order = sorted(self.rows)
        self.columns = {row: sorted(cells) for row, cells in self.rows.items()}
        self.left = MAX_MATCHES

    def inside(self, area: Area):
        first, last = bisect.bisect_left(self.order, area[0]), bisect.bisect_right(self.order, area[2])
        self.left -= last - first + 1
        if self.left < 0:
            raise TooMuch
        for row in self.order[first:last]:
            columns = self.columns[row]
            for column in columns[bisect.bisect_left(columns, area[1]):bisect.bisect_right(columns, area[3])]:
                yield self.rows[row][column]


# ---------------------------------------------------------------- Formatting

@dataclass
class Format:
    paint: colour.RGB | str = (0, 0, 0)
    size: float = 11
    fill: colour.RGB | str = NONE
    code: str = ""


class Styles:
    def __init__(self, root: ET.Element | None, theme: dict[str, colour.RGB]):
        self.theme = theme
        own = [colour.from_hex((el.get("rgb") or "")[-6:]) for el in _children(root, "colors", "indexedColors", "rgbColor")]
        self.palette = own or [colour.from_hex(c) for c in PALETTE[:8] + PALETTE]
        codes = {_index(el.get("numFmtId")): el.get("formatCode") or "" for el in _children(root, "numFmts", "numFmt")}
        fonts, fills = _children(root, "fonts", "font"), _children(root, "fills", "fill")
        self.formats = []
        for xf in _children(root, "cellXfs", "xf"):
            f = Format()
            number = _index(xf.get("numFmtId"))
            f.code = codes.get(number) or ("yyyy" if 14 <= number <= 22 or 45 <= number <= 47 else "")
            if (n := _index(xf.get("fontId"))) < len(fonts):
                f.paint, f.size = self.paint(_child(fonts[n], "color")) or f.paint, self.size(fonts[n]) or f.size
            if (n := _index(xf.get("fillId"))) < len(fills):
                f.fill = self.fill(fills[n])
            self.formats.append(f)
        self.changes = _children(root, "dxfs", "dxf")      # what rules can change about a cell

    def of(self, index: int) -> Format:
        return self.formats[index] if index < len(self.formats) else Format()

    @staticmethod
    def size(font: ET.Element | None) -> float:
        size = _child(font, "sz")
        return _number(size.get("val")) if size is not None else 0

    def paint(self, el: ET.Element | None) -> colour.RGB | str | None:
        if el is None or _is_true(el.get("auto")):
            return None
        rgb: colour.RGB | None = None
        if el.get("rgb"):
            rgb = colour.from_hex((el.get("rgb") or "")[-6:])
        elif el.get("theme"):
            n = _index(el.get("theme"))
            rgb = self.theme.get(THEME[n]) if n < len(THEME) else None
        elif el.get("indexed"):
            n = _index(el.get("indexed"))
            rgb = {64: (0, 0, 0), 65: colour.WHITE}.get(n) or (self.palette[n] if n < len(self.palette) else None)
        if rgb is None:
            return UNKNOWN
        if tint := max(-1.0, min(1.0, _number(el.get("tint")))):
            h, l, s = colorsys.rgb_to_hls(*(c / 255 for c in rgb))
            l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
            rgb = tuple(round(c * 255) for c in colorsys.hls_to_rgb(h, l, s))  # type: ignore[assignment]
        return rgb

    def fill(self, el: ET.Element | None, in_rule: bool = False) -> colour.RGB | str:
        if _child(el, "gradientFill") is not None:
            return UNKNOWN
        pattern = _child(el, "patternFill")
        kind = pattern.get("patternType") or ("solid" if in_rule else "none") if pattern is not None else "none"
        if kind == "none":
            return NONE
        if kind != "solid":
            return UNKNOWN
        # Rules keep the colour of a solid fill in the other of the two places
        return self.paint(_child(pattern, "bgColor" if in_rule else "fgColor")) or (UNKNOWN if in_rule else (0, 0, 0))


def _sections(code: str) -> list[str]:
    """The sections of a number format, for positive and negative numbers, zero and text."""
    return re.sub(r'"[^"]*"?|\\.|\[[^\]]*\]?|_.|\*.', lambda m: "x" if m[0][0] in '"\\' and len(m[0]) > 2 or m[0][0] == "\\" else "",
                  code).split(";")


def _hides_text(code: str) -> bool:
    sections = _sections(code)
    return len(sections) == 4 and "@" not in sections[3]


def _shown_number(value: str, code: str, epoch: datetime) -> str:
    """A number the way a reader sees it, as far as dates are concerned."""
    sections = _sections(code)
    n = _number(value)
    section = sections[1 if n < 0 and len(sections) > 1 else 2 if n == 0 and len(sections) > 2 else 0]
    if code and not section.strip() and len(sections) > 1:
        return ""
    if re.search(r"[ymdhs]", section.replace("General", ""), re.I) and 0 <= n < 2_958_466:
        moment = epoch + timedelta(days=n)
        return moment.strftime("%Y-%m-%d" if n == int(n) else "%Y-%m-%d %H:%M")
    return value


# ---------------------------------------------------------------- A sheet

@dataclass
class Sheet:
    cells: list[Cell] = field(default_factory=list)
    hidden_rows: set[int] = field(default_factory=set)
    formulas: list[tuple[str, str]] = field(default_factory=list)      # where, and text in it that the cell does not show
    hidden_columns: list[tuple[int, int]] = field(default_factory=list)
    rest: dict[str, list[ET.Element]] = field(default_factory=dict)    # everything after the cells

    def column_hidden(self, column: int) -> bool:
        return any(first <= column <= last for first, last in self.hidden_columns)


def _read(z: zipfile.ZipFile, name: str, strings: list, styles: Styles, epoch: datetime) -> Sheet:
    """Reads a sheet row by row, as it can be very large."""
    sheet = Sheet()
    row = column = depth = 0
    with z.open(name) as f:
        for event, el in ET.iterparse(f, events=("start", "end")):
            tag = _local(el)
            depth += 1 if event == "start" else -1
            if event == "start":
                if tag == "row":
                    row, column = _index(el.get("r")) or row + 1, 0
                    if _is_true(el.get("hidden")) or el.get("ht") and _number(el.get("ht"), 99) < 2:
                        sheet.hidden_rows.add(row)
                continue
            if tag == "c":
                place = _position(el.get("r"))
                row, column = place or (row, column + 1)
                _read_cell(el, row, column, sheet, strings, styles, epoch)
                el.clear()
            elif tag == "row":
                el.clear()
            elif tag == "col":
                if _is_true(el.get("hidden")) or el.get("width") and _number(el.get("width"), 99) < 0.3:
                    sheet.hidden_columns.append((_index(el.get("min")), _index(el.get("max"))))
            elif depth == 1 and tag not in ("sheetData", "cols"):
                sheet.rest.setdefault(tag, []).append(el)
    return sheet


def _read_cell(el: ET.Element, row: int, column: int, sheet: Sheet, strings: list, styles: Styles, epoch: datetime) -> None:
    kind, style = el.get("t") or "n", _index(el.get("s"))
    value = next((v.text or "" for v in el if _local(v) == "v"), "")
    pieces: list[tuple[ET.Element | None, str]] = []
    if kind == "s":
        n = _index(value)
        if n < len(strings):
            pieces, strings[n][1] = strings[n][0], True
    elif kind == "inlineStr":
        pieces = _strings(inline) if (inline := _child(el, "is")) is not None else []
    elif kind == "n":
        pieces = [(None, _shown_number(value, styles.of(style).code, epoch))] if value else []
    else:
        pieces = [(None, {"1": "TRUE", "0": "FALSE"}.get(value, value) if kind == "b" else value)]
    if any(text for _, text in pieces):
        sheet.cells.append(Cell(row, column, style, pieces, kind not in ("n", "b", "e")))
    formula = _child(el, "f")
    for text in _constants(formula.text if formula is not None else ""):
        if text not in value:
            sheet.formulas.append((_name(row, column), text))


def _constants(formula: str | None) -> list[str]:
    """Longer pieces of text written into a formula."""
    return [s.replace('""', '"') for s in re.findall(r'"((?:[^"]|"")*)"', formula or "") if len(s) >= 40]


class Findings:
    """Collects cells, so that a sheet gives one line per trick and not one per cell."""

    def __init__(self) -> None:
        self.found: dict[tuple[str, str, str], list[tuple[str, str]]] = {}

    def add(self, level: str, kind: str, cell: str, text: str, note: str = "") -> None:
        self.found.setdefault((level, kind, note), []).append((cell, text))

    def report(self, sheet: str, report: Report) -> None:
        for (level, kind, note), cells in self.found.items():
            names = list(dict.fromkeys(name for name, _ in cells))
            where = f"{sheet}, cell{'s' if len(names) > 1 else ''} {', '.join(names[:5])}"
            if len(names) > 5:
                where += f" and {len(names) - 5} more"
            report.add(level, kind, where, "\n".join(text for _, text in cells), note)


def _scan_cells(sheet: Sheet, label: str, styles: Styles, styled: list[Area], report: Report) -> None:
    grid, out = Grid(sheet.cells), Findings()
    covered, in_table, rules = set(), set(), {}
    for area in (a for el in sheet.rest.get("mergeCells", []) for m in el for a in _areas(m.get("ref"))):
        covered.update(id(c) for c in grid.inside(area) if (c.row, c.column) != area[:2])
    for area in styled:
        in_table.update(id(c) for c in grid.inside(area))
    for block in sheet.rest.get("conditionalFormatting", []):
        for rule in _children(block, "cfRule"):
            if rule.get("dxfId") and (n := _index(rule.get("dxfId"))) < len(styles.changes):
                for area in _areas(block.get("sqref")):
                    for c in grid.inside(area):
                        rules.setdefault(id(c), []).append(styles.changes[n])
    far = _far_away(sheet.cells)

    hidden_columns = {c: sheet.column_hidden(c) for c in {cell.column for cell in sheet.cells}}
    lines: dict[int, list[str]] = {}
    for c in sheet.cells:
        name, look = _name(c.row, c.column), styles.of(c.style)
        changes = rules.get(id(c), [])
        behind = look.fill if look.fill != NONE else colour.WHITE
        unsure = ""
        if any(_child(ch, "fill") is not None for ch in changes):
            unsure = "a rule for this cell can give it another background"
        elif look.fill == NONE and id(c) in in_table:
            unsure = "the style of the table may give it another background"
        whole = ""
        if id(c) in covered:
            whole = "cell that a merged cell covers"
        elif c.is_text and _hides_text(look.code):
            whole = "text hidden by a number format"
        shown = []
        for rpr, text in c.pieces:
            paint, size = look.paint, look.size
            if rpr is not None:
                paint, size = styles.paint(_child(rpr, "color")) or (0, 0, 0), styles.size(rpr) or size
            reasons = []
            if size <= 2:
                reasons.append(f"tiny text ({size:g} pt)")
            if UNKNOWN not in (paint, behind) and colour.near(paint, behind):
                reasons.append("text colour matches the background")
            certain = whole or ", ".join(reasons if not unsure else [r for r in reasons if r.startswith("tiny")])
            if not text.strip() and not invisible.count(text):
                shown.append(text)
            elif certain:
                if c.is_text:
                    out.add("high", certain, name, text)
            else:
                if reasons and c.is_text:
                    out.add("medium", reasons[0], name, text, unsure)
                elif c.is_text and any(_vanishes(ch, look, styles) for ch in changes):
                    out.add("medium", "text that a rule can hide", name, text, "conditional formatting")
                shown.append(text)
        if not (text := "".join(shown)):
            continue
        if invisible.count(text):
            report.add_invisible(text, f"{label}, cell {name}")
        if c.row in sheet.hidden_rows or hidden_columns[c.column]:
            if c.is_text:
                out.add("medium", "hidden row" if c.row in sheet.hidden_rows else "hidden column", name, text)
            continue
        if id(c) in far and c.is_text:
            out.add("medium", "cell far away from the others", name, text)
        lines.setdefault(c.row, []).append(invisible.strip(text))
    for name, text in sheet.formulas:
        out.add("medium", "text inside a formula", name, text, "not shown in the cell")
    out.report(label, report)
    report.visible.extend("\t".join(lines[row]) for row in sorted(lines))


def _vanishes(change: ET.Element, look: Format, styles: Styles) -> bool:
    """Whether a rule makes the text of a cell disappear."""
    code = _child(change, "numFmt")
    if code is not None and _hides_text(code.get("formatCode") or ""):
        return True
    paint = styles.paint(_child(_child(change, "font"), "color"))
    fill = styles.fill(_child(change, "fill"), in_rule=True)
    behind = fill if fill != NONE else look.fill if look.fill != NONE else colour.WHITE
    return paint is not None and UNKNOWN not in (paint, behind) and colour.near(paint, behind)


def _far_away(cells: list[Cell]) -> set[int]:
    """Cells that nobody finds by scrolling a little."""
    limits = []
    for values, gap in ((sorted({c.row for c in cells}), FAR_ROWS), (sorted({c.column for c in cells}), FAR_COLUMNS)):
        limits.append(next((b for a, b in zip([0, *values], values) if b - a > gap), None))
    return {id(c) for c in cells if limits[0] and c.row >= limits[0] or limits[1] and c.column >= limits[1]}


def _scan_rest(sheet: Sheet, label: str, report: Report) -> None:
    """What a sheet contains besides cells and drawings."""
    for el in sheet.rest.get("dataValidations", []):
        for rule in el:
            if text := " ".join(t for t in (rule.get("promptTitle"), rule.get("prompt"), rule.get("errorTitle"), rule.get("error")) if t):
                report.add("medium" if len(text) > 200 else "info", "input message", label, text, "only shown when the cell is used")
    for el in sheet.rest.get("hyperlinks", []):
        for link in el:
            if len(tip := link.get("tooltip") or "") > 100:
                report.add("medium", "long tooltip of a link", label, tip)
    for el in sheet.rest.get("headerFooter", []):
        for part in el:
            code = part.text or ""
            text = re.sub(r'&(?:"[^"]*"|K[0-9A-Fa-f]{6}|K\d\d[+-]\d{3}|\d+|.)', " ", code, flags=re.S).strip()
            if any(c.isalnum() for c in text):
                white = re.search(r"&K(FFFFFF|00\+000)", code, re.I)
                report.add("high" if white else "medium" if len(text) > 200 else "info",
                           "white text in a printed header or footer" if white else "printed header or footer", label, text,
                           "only shown on paper and in the page view")


# ---------------------------------------------------------------- The workbook

def scan(data: bytes, report: Report) -> None:
    z = zipfile.ZipFile(io.BytesIO(data))
    if sum(i.file_size for i in z.infolist()) > docx.MAX_UNPACKED:
        report.not_checked = "unpacks to more than 500 MB"
        return
    kinds = {name: tag.rsplit("}", 1)[-1] for name, tag in docx.xml_parts(z, docx.root_tag)}

    def part(name: str) -> ET.Element:
        return docx.parse(z.read(name))

    def first(kind: str) -> ET.Element | None:
        return next((part(n) for n, k in kinds.items() if k == kind), None)

    main = next((n for n, kind in kinds.items() if kind == "workbook"), "")
    if not main:
        binary = any(n.lower().endswith("workbook.bin") for n in z.namelist())      # .xlsb
        report.not_checked = "this type is not supported" if binary else "no workbook found in it"
        return
    book = part(main)
    links = docx.links(z, main)
    settings = _child(book, "workbookPr")
    epoch = datetime(1904, 1, 1) if settings is not None and _is_true(settings.get("date1904")) else datetime(1899, 12, 30)
    theme = next((part(target) for kind, target in links.values() if kind == "theme" and target in kinds), None)
    theme = theme if theme is not None else first("theme")
    empty = ET.Element(pptx.p("sld"))
    styles = Styles(first("styleSheet"), pptx.Look(empty, theme).colours)
    table = first("sst")
    strings = [[_strings(si), False] for si in _children(table, "si")]

    labels: dict[str, tuple[str, str]] = {}
    for number, el in enumerate(_children(book, "sheets", "sheet"), 1):
        target = links.get(next((v for k, v in el.attrib.items() if k.endswith("}id")), ""), ("", ""))[1]
        if target not in kinds:
            report.not_checked = "a sheet could not be found in it"
            return
        labels[target] = (f"sheet {number}", el.get("state") or "")
    for name in (n for n, kind in kinds.items() if kind == "worksheet" and n not in labels):
        labels[name] = (f"unused sheet {sum(state == 'unused' for _, state in labels.values()) + 1}", "unused")

    try:
        for name, (label, state) in labels.items():
            before = len(report.visible)
            if kinds[name] == "worksheet":
                sheet = _read(z, name, strings, styles, epoch)
                text = "\n".join(c.text for c in sheet.cells if c.is_text)
                kind = {"hidden": "hidden sheet", "veryHidden": "hidden sheet that Excel does not list",
                        "unused": "sheet that is not part of the workbook"}.get(state)
                if kind and text:
                    report.add("medium" if state == "hidden" else "high", kind, label, text)
                parts = [(k, t) for k, t in docx.links(z, name).values() if t in kinds]
                styled = [area for k, t in parts if k in ("table", "pivotTable") for area in _table(part(t))]
                _scan_cells(sheet, label, styles, styled, report)
                _scan_rest(sheet, label, report)
                filled = any(styles.of(c.style).fill not in (NONE, colour.WHITE) for c in sheet.cells)
                doubt = "the cells behind it may be coloured" if filled or styled else ""
            else:
                parts, doubt = [(k, t) for k, t in docx.links(z, name).values() if t in kinds], ""
            for target in (t for k, t in parts if k == "drawing"):
                _scan_drawing(part(target), label, theme, doubt, report)
            if state in ("hidden", "veryHidden", "unused"):
                del report.visible[before:]
    except TooMuch:
        report.not_checked = "too many areas of cells in it"
        return

    if unused := "\n".join(text for pieces, used in strings if not used and (text := "".join(t for _, t in pieces)).strip()):
        report.add("medium", "text that no cell uses", "the file", unused, "left over from earlier, or added by hand")
    for si in _children(table, "si"):
        if aid := "".join(t.text or "" for r in _children(si, "rPh") for t in _children(r, "t")):
            report.add("medium" if len(aid) > 60 else "info", "reading aid of a cell", "the file", aid, "usually not shown")
    _scan_names(book, report)
    threads = [part(n) for n, kind in kinds.items() if kind == "ThreadedComments"]
    answered = {(el.get("ref"), text) for root in threads for el in root if (text := _comment(el, root))}
    for root in (*threads, *(part(n) for n, kind in kinds.items() if kind == "comments")):
        _scan_comments(root, answered, report)
    for name, kind in kinds.items():
        if kind == "pivotCacheDefinition":
            kept = "\n".join(dict.fromkeys(el.get("v") or "" for el in part(name).iter() if _local(el) == "s"))
            if kept.strip():
                report.add("info", "data kept for a pivot table", "the file", kept)
        elif kind == "macrosheet":
            report.add("high", "macros (Excel 4.0)", "the file", note="do not enable them; their text was not checked")
        elif kind == "revisions":
            if old := "\n".join(t.text for t in part(name).iter() if _local(t) == "t" and (t.text or "").strip()):
                report.add("medium", "history of changes", "the file", old)
        elif kind == "chartSpace":
            for t in part(name).iter():
                if _local(t) == "t" and (text := t.text or "").strip():
                    report.add_invisible(text, "a chart")
                    report.visible.append(invisible.strip(text))
        elif name.lower().startswith("customxml/"):
            docx.scan_custom_xml(name, part(name), report)
    docx.scan_properties(z, z.namelist(), report)
    docx.scan_package(z, z.namelist(), report)


def _table(root: ET.Element) -> list[Area]:
    place = root if root.get("ref") else _child(root, "location")
    return _areas(place.get("ref")) if place is not None else []


def _scan_drawing(root: ET.Element, label: str, theme: ET.Element | None, doubt: str, report: Report) -> None:
    """Shapes on a sheet are built like those on a slide."""
    for el in root.iter():
        if el.tag.startswith(DRAWING):
            el.tag = pptx.p(el.tag[len(DRAWING):])
    slide = ET.Element(pptx.p("sld"))
    tree = ET.SubElement(ET.SubElement(slide, pptx.p("cSld")), pptx.p("spTree"))
    tree.extend(child for anchor in root for child in anchor)
    label = f"{label}, drawing"
    pptx.scan_slide(pptx.Look(slide, theme), label, None, report, doubt)
    docx.scan_objects(slide, label, report)


def _scan_names(book: ET.Element, report: Report) -> None:
    for number, el in enumerate(_children(book, "definedNames", "definedName"), 1):
        texts = [el.get(k) or "" for k in ("comment", "description", "help", "statusBar", "customMenu")]
        texts += re.findall(r'"((?:[^"]|"")*)"', el.text or "")
        if text := "\n".join(t for t in texts if t.strip()):
            report.add("medium" if len(text) > 40 else "info", "text in a defined name", f"name {number}", text,
                       "only shown in the name manager", el.get("name") or "")


def _comment(el: ET.Element, root: ET.Element) -> str:
    body = _child(el, "text")
    if body is None:
        return ""
    return body.text or "" if _local(root) == "ThreadedComments" else "".join(t for _, t in _strings(body))


def _scan_comments(root: ET.Element, threads: set[tuple[str | None, str]], report: Report) -> None:
    authors = [a.text or "" for a in _children(root, "authors", "author")]
    for number, el in enumerate(_children(root, "threadedComment") or _children(root, "commentList", "comment"), 1):
        text = _comment(el, root)
        n = _index(el.get("authorId"))
        author = authors[n] if n < len(authors) else ""
        # Excel keeps a copy of each thread for old versions, after a standard text of about 300 characters
        copy = author.startswith("tc=") and len(text) < 1000 and any(
            ref == el.get("ref") and text.endswith(thread) and len(text) - len(thread) < 500 for ref, thread in threads)
        if text.strip() and not copy:
            place = _position(el.get("ref"))
            report.add("medium", "comment", f"comment {number}" + (f", cell {_name(*place)}" if place else ""), text,
                       "not part of the cells", author)
