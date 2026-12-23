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
