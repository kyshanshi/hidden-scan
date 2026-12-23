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
