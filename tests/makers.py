"""Small documents for the tests, built from scratch so that nothing binary is kept in the repository."""
import io
import zipfile

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = (f'xmlns:w="{W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml"')
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CORE = 'xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:d="urn:d"'
CUSTOM = 'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"'
BINARY = b"\x01\0\x02"


def run(text, props=""):
    return f'<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


def para(*runs, props=""):
    return f"<w:p><w:pPr>{props}</w:pPr>{''.join(runs)}</w:p>"


def table(cell, cell_props="", row_props="", style=""):
    return (f"<w:tbl><w:tblPr>{style}</w:tblPr><w:tr><w:trPr>{row_props}</w:trPr><w:tc><w:tcPr>{cell_props}</w:tcPr>"
            f"{cell}</w:tc></w:tr></w:tbl>")


def docx(body, styles="", extra=None, main="word/document.xml", before_body=""):
    parts = {
        "[Content_Types].xml": "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'/>",
        main: f"<w:document {NS}>{before_body}<w:body>{body}</w:body></w:document>",
        "word/styles.xml": f"<w:styles {NS}>{styles}</w:styles>",
        **(extra or {}),
    }
    return archive(parts)


def archive(files):
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in files.items():
            z.writestr(name, content)
    return out.getvalue()


def rels(*entries):
    items = "".join(f'<Relationship Id="r{i}" Type="{OFFICE}/{kind}" Target="{target}" {mode}/>'
                    for i, (kind, target, mode) in enumerate(entries))
    return f'<Relationships xmlns="{RELS}">{items}</Relationships>'


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
PNS = (f'xmlns:p="{P}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{OFFICE}" '
       'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"')
THEME = ("<a:theme xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:themeElements><a:clrScheme>"
         "<a:dk1><a:sysClr val='windowText' lastClr='000000'/></a:dk1><a:lt1><a:sysClr val='window' lastClr='FFFFFF'/></a:lt1>"
         "<a:dk2><a:srgbClr val='1F2A44'/></a:dk2><a:accent1><a:srgbClr val='156082'/></a:accent1>"
         "<a:hlink><a:srgbClr val='0563C1'/></a:hlink></a:clrScheme><a:fmtScheme><a:bgFillStyleLst>"
         "<a:solidFill><a:schemeClr val='phClr'/></a:solidFill><a:gradFill/></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>")
COLOUR_MAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" hlink="hlink"/>'


def fill(value):
    return f'<a:solidFill><a:srgbClr val="{value}"/></a:solidFill>'


def words(text, props=""):
    """A run of text on a slide."""
    return f"<a:r><a:rPr>{props}</a:rPr><a:t>{text}</a:t></a:r>"


def box(*runs, at=(100, 100, 300, 50), look="", hidden=False, ph="", body="<a:bodyPr/>", style=""):
    """A text box. Positions are in points, on a slide of 960 x 540."""
    where = ""
    if at:
        x, y, w, h = (round(n * 12700) for n in at)
        where = f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
    flag = 'hidden="1"' if hidden else ""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box" {flag}/><p:cNvSpPr/><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            f"<p:spPr>{where}{look}</p:spPr>{style}<p:txBody>{body}<a:lstStyle/><a:p>{''.join(runs)}</a:p></p:txBody></p:sp>")


def slide(*objects, kind="sld", props="", background="", end=""):
    return (f"<p:{kind} {PNS} {props}><p:cSld>{background}<p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{''.join(objects)}"
            f"</p:spTree></p:cSld>{end}</p:{kind}>")


def pptx(*slides, extra=None, layout=(), master=(), links=()):
    """A presentation. `links` are further relations of the first slide."""
    ids = "".join(f'<p:sldId id="{256 + i}" r:id="r{i}"/>' for i in range(len(slides)))
    parts = {
        "[Content_Types].xml": "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'/>",
        "ppt/presentation.xml": f'<p:presentation {PNS}><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/>'
                                "</p:presentation>",
        "ppt/_rels/presentation.xml.rels": rels(*[("slide", f"slides/slide{i}.xml", "") for i in range(1, len(slides) + 1)]),
        "ppt/slideLayouts/slideLayout1.xml": slide(*layout, kind="sldLayout"),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": rels(("slideMaster", "../slideMasters/slideMaster1.xml", "")),
        "ppt/slideMasters/slideMaster1.xml": slide(*master, kind="sldMaster", end=COLOUR_MAP),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels(("theme", "../theme/theme1.xml", "")),
        "ppt/theme/theme1.xml": THEME,
    }
    for i, content in enumerate(slides, 1):
        parts[f"ppt/slides/slide{i}.xml"] = content
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = rels(("slideLayout", "../slideLayouts/slideLayout1.xml", ""),
                                                            *(links if i == 1 else ()))
    return archive({**parts, **(extra or {})})


S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SNS = f'xmlns="{S}" xmlns:r="{OFFICE}"'


def cell(ref, text, style=0):
    """A cell with its text in it, or with ready-made XML such as <v>5</v>."""
    if text.startswith("<"):
        return f'<c r="{ref}" s="{style}">{text}</c>'
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{text}</t></is></c>'


def sheet(*rows, before="", after=""):
    """Each row is its content, or a pair of its content and its attributes."""
    out = "".join(f"<row {row[1]}>{row[0]}</row>" if isinstance(row, tuple) else f"<row>{row}</row>" for row in rows)
    return f"<worksheet {SNS}>{before}<sheetData>{out}</sheetData>{after}</worksheet>"


def look(font="", fill="", code=""):
    """The formatting of a cell: XML for its font and fill, and a number format."""
    return font, fill and f'<patternFill patternType="solid"><fgColor {fill}/></patternFill>', code


def xlsx(*sheets, looks=(), states=(), extra=None, links=(), names="", rules=()):
    """A workbook. `looks` are the styles 1, 2, ... and `links` are the relations of the first sheet."""
    looks = [look(), *looks]
    states = [*states, *[""] * (len(sheets) - len(states))]
    entries = "".join(f'<sheet name="S{i}" sheetId="{i}" state="{state or "visible"}" r:id="r{i}"/>' for i, state in enumerate(states))
    parts = {
        "[Content_Types].xml": "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'/>",
        "xl/workbook.xml": f"<workbook {SNS}><sheets>{entries}</sheets><definedNames>{names}</definedNames></workbook>",
        "xl/_rels/workbook.xml.rels": rels(*[("worksheet", f"worksheets/sheet{i}.xml", "") for i in range(1, len(sheets) + 1)],
                                           ("theme", "theme/theme1.xml", "")),
        "xl/theme/theme1.xml": THEME,
        "xl/styles.xml": (
            f"<styleSheet {SNS}><numFmts>" + "".join(f'<numFmt numFmtId="{170 + i}" formatCode="{c}"/>' for i, (_, _, c) in enumerate(looks))
            + "</numFmts><fonts>" + "".join(f"<font>{f}</font>" for f, _, _ in looks) + "</fonts><fills>"
            + "".join(f"<fill>{f}</fill>" for _, f, _ in looks) + "</fills><cellXfs>"
            + "".join(f'<xf numFmtId="{170 + i if c else 0}" fontId="{i}" fillId="{i}"/>' for i, (_, _, c) in enumerate(looks))
            + f"</cellXfs><dxfs>{''.join(rules)}</dxfs></styleSheet>"),
        "xl/worksheets/_rels/sheet1.xml.rels": rels(*links),
        **{f"xl/worksheets/sheet{i}.xml": content for i, content in enumerate(sheets, 1)},
    }
    return archive({**parts, **(extra or {})})


OASIS = "urn:oasis:names:tc:opendocument:xmlns:"
ONS = " ".join(f'xmlns:{short}="{OASIS}{name}:1.0"' for short, name in (
    ("office", "office"), ("style", "style"), ("text", "text"), ("table", "table"), ("draw", "drawing"), ("presentation", "presentation"),
    ("meta", "meta"), ("number", "datastyle"), ("form", "form"), ("fo", "xsl-fo-compatible"), ("svg", "svg-compatible"),
    ("config", "config"), ("script", "script"))) + (
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xlink="http://www.w3.org/1999/xlink"'
    ' xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"')
PAGE_STYLE = ('<style:page-layout style:name="L"><style:page-layout-properties fo:page-width="960pt" fo:page-height="540pt"/>'
              "</style:page-layout>")


def ostyle(name, family, attributes="", **props):
    """A style. The properties are given by their kind, as in text='fo:color="#ffffff"'."""
    inside = "".join(f"<style:{kind.replace('_', '-')}-properties {value}/>" for kind, value in props.items())
    return f'<style:style style:name="{name}" style:family="{family}" {attributes}>{inside}</style:style>'


def odf(body, styles="", common="", masters="", kind="text", extra=None):
    """An OpenDocument file. `styles` are those of the content, `common` and `masters` go into styles.xml."""
    return archive({
        "mimetype": f"application/vnd.oasis.opendocument.{kind}",
        "content.xml": f"<office:document-content {ONS}><office:automatic-styles>{styles}</office:automatic-styles><office:body>"
                       f"<office:{kind}>{body}</office:{kind}></office:body></office:document-content>",
        "styles.xml": f"<office:document-styles {ONS}><office:styles>{common}</office:styles><office:automatic-styles>{PAGE_STYLE}{styles}"
                      f"</office:automatic-styles><office:master-styles>{masters}</office:master-styles></office:document-styles>",
        "META-INF/manifest.xml": f'<manifest:manifest xmlns:manifest="{OASIS}manifest:1.0"/>',
        **(extra or {}),
    })


def pdf(draw, **metadata):
    """A one-page PDF. draw(page) puts something on it."""
    import pymupdf
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Quarterly report")
    draw(page)
    if metadata:
        doc.set_metadata(metadata)
    return doc.tobytes()
