import io
import time
import zipfile

import pytest
from makers import BINARY, ONS, archive, docx, odf, ostyle, para, run

from hidden_scan import scan_bytes

SECRET = "secret words"
LONG = "a long text that nobody who opens the document would ever get to see, but that programs read all the same, word by word"
MATCHES = "text colour matches the background"
WHITE = ostyle("W", "text", text='fo:color="#ffffff"')


def scan(data, name="file.odt"):
    [report] = scan_bytes(data, name)
    assert not report.not_checked
    return report


def found(report):
    return [(f.level, f.kind, f.text) for f in report.findings]


def p(content, style=""):
    return f'<text:p text:style-name="{style}">{content}</text:p>'


def span(style, content=SECRET):
    return f'<text:span text:style-name="{style}">{content}</text:span>'


# ---------------------------------------------------------------- Texts

def test_an_ordinary_text_is_clean():
    report = scan(odf(p('Report<text:s text:c="2"/>one<text:tab/>two<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation>'
                        "<text:note-body><text:p>A note</text:p></text:note-body></text:note>")
                      + "<text:list><text:list-item><text:p>Point</text:p></text:list-item></text:list>",
                      masters="<style:master-page style:name='M'><style:header><text:p>Head</text:p></style:header></style:master-page>",
                      extra={"meta.xml": f"<office:document-meta {ONS}><office:meta><meta:generator>Office</meta:generator></office:meta></office:document-meta>"}))
    assert report.findings == []
    assert report.visible == ["Report one\ttwo", "A note", "Point", "Head"]


@pytest.mark.parametrize("props, reason", [
    ('text:display="none"', "hidden font effect"),
    ('fo:color="#ffffff"', MATCHES),
    ('fo:color="#fafafa"', MATCHES),
    ('fo:font-size="1pt"', "tiny text (1 pt)"),
    ('fo:font-size="0.3mm"', "tiny text (0.85 pt)"),
    ('fo:font-size="5%"', "tiny text (0.6 pt)"),
    ('style:text-position="super 1%"', "tiny text (0.12 pt)"),
    ('style:text-scale="1%"', "characters squeezed to 1% width"),
    ('loext:opacity="0%"', "transparent text"),
    ('fo:color="#112233" fo:background-color="#112233"', MATCHES),
])
def test_hidden_text(props, reason):
    for body, styles in ((p(f"Shown {span('H')} shown"), ostyle("H", "text", text=props)), (p(SECRET, "H"), ostyle("H", "paragraph", text=props)),
                         (p(SECRET, "Child"), ostyle("H", "paragraph", text=props) + ostyle("Child", "paragraph", 'style:parent-style-name="H"'))):
        report = scan(odf(body, styles))
        assert found(report) == [("high", reason, SECRET)]
        assert SECRET not in "".join(report.visible)


@pytest.mark.parametrize("body, styles", [
    (p(span("W")), WHITE.replace('fo:color="#ffffff"', 'fo:color="#ffffff" fo:background-color="#000080"')),
    (p(span("W"), "Dark"), WHITE + ostyle("Dark", "paragraph", paragraph='fo:background-color="#000080"')),
    (p(SECRET, "Auto"), ostyle("Auto", "paragraph", text='fo:color="#ffffff" style:use-window-font-color="true"')),
    (f'<table:table><table:table-row><table:table-cell table:style-name="Dark">{p(span("W"))}</table:table-cell></table:table-row></table:table>',
     WHITE + ostyle("Dark", "table-cell", table_cell='fo:background-color="#000080"')),
    (p(f'<draw:frame draw:style-name="Dark"><draw:text-box>{p(span("W"))}</draw:text-box></draw:frame>'),
     WHITE + ostyle("Dark", "graphic", graphic='draw:fill="solid" draw:fill-color="#000080"')),
    (p(SECRET, "Small"), ostyle("Small", "paragraph", text='fo:font-size="7pt" fo:color="#666666"')),
])
def test_readable_text_is_not_reported(body, styles):
    report = scan(odf(body, styles))
    assert report.findings == [] and SECRET in report.visible


def test_white_text_that_may_lie_on_another_object_is_only_medium():
    box = f'<draw:frame><draw:text-box>{p(span("W"))}</draw:text-box></draw:frame>'
    dark = '<draw:custom-shape draw:style-name="Dark"/>'
    styles = WHITE + ostyle("Dark", "graphic", graphic='draw:fill="solid" draw:fill-color="#000080"')
    assert found(scan(odf(p(box), styles))) == [("high", MATCHES, SECRET)]
    [finding] = scan(odf(p(dark + box), styles)).findings
    assert (finding.level, finding.note) == ("medium", "another object may be behind it")


def table(cell="", row="", column="", kind="table-cell"):
    return (f"<table:table><table:table-column {column}/><table:table-row {row}><table:{kind} {cell}>{p(SECRET)}</table:{kind}>"
            "</table:table-row></table:table>")


@pytest.mark.parametrize("body, styles, kind", [
    (f'<text:section text:display="none">{p(SECRET)}</text:section>', "", "hidden section"),
    (p(f'<text:hidden-paragraph text:is-hidden="true"/>{SECRET}'), "", "hidden paragraph"),
    (table(row='table:visibility="collapse"'), "", "hidden table row"),
    (table(row='table:style-name="Flat"'), ostyle("Flat", "table-row", table_row='style:row-height="0cm"'), "hidden table row"),
    (table(column='table:visibility="collapse"'), "", "hidden table column"),
    (table(kind="covered-table-cell"), "", "table cell that another cell covers"),
    (p(f'<draw:frame svg:x="-20in" svg:y="1in"><draw:text-box>{p(SECRET)}</draw:text-box></draw:frame>'), "", "object placed off the page"),
    (p(f'<draw:frame draw:display="none"><draw:text-box>{p(SECRET)}</draw:text-box></draw:frame>'), "", "hidden object"),
    (p(f'<text:hidden-text text:is-hidden="true" text:string-value="{SECRET}"/>'), "", "text of a condition that is not shown"),
    (f"<text:tracked-changes><text:changed-region><text:deletion>{p(SECRET)}</text:deletion></text:changed-region></text:tracked-changes>", "",
     "deleted text kept by tracked changes"),
])
def test_other_ways_to_hide_text(body, styles, kind):
    report = scan(odf(p("Shown") + body, styles))
    assert found(report) == [("high", kind, SECRET)]
    assert report.visible == ["Shown"]


@pytest.mark.parametrize("body, kind", [
    (LONG, "text outside of paragraphs"),
    (f"<text:list>{LONG}</text:list>", "text outside of paragraphs"),
    (f'<x:thing xmlns:x="urn:x">{LONG}</x:thing>', "text outside of paragraphs"),
    (p(f'<text:bookmark text:name="{LONG}"/>'), "long text in an attribute"),
    (p(f'<text:toc-mark text:string-value="{LONG}"/>'), "index entry"),
    (p(f'<text:conditional-text text:string-value-if-true="{LONG}">No</text:conditional-text>'), "text of a condition that is not shown"),
    (p(f'<text:variable-set text:display="none">{LONG}</text:variable-set>'), "field that is not displayed"),
    (p(f'<text:a office:title="{LONG}">link</text:a>'), "long tooltip of a link"),
    (f'<text:user-field-decls><text:user-field-decl office:string-value="{LONG}"/></text:user-field-decls>', "variable that is not shown"),
    (f'<office:forms><form:form><form:hidden form:value="{LONG}"/></form:form></office:forms>', "hidden form field"),
    (p(f"<office:annotation><dc:creator>A name</dc:creator>{p(LONG)}</office:annotation>"), "comment"),
    (p(f"<text:script>{LONG}</text:script>"), "script"),
])
def test_text_in_unusual_places(body, kind):
    report = scan(odf(p("Shown") + body))
    assert found(report) == [("medium", kind, LONG)]
    assert LONG not in "".join(report.visible)


def test_text_in_the_header_with_the_styles_of_the_master_page():
    master = f'<style:master-page style:name="M"><style:footer>{p(span("W"))}</style:footer></style:master-page>'
    [finding] = scan(odf(p("Shown"), WHITE, masters=master)).findings
    assert (finding.level, finding.kind, finding.where) == ("high", MATCHES, "footer, paragraph 1")


# ---------------------------------------------------------------- Presentations

def frame(content, at=(100, 100, 300, 50), attributes="", style=""):
    x, y, w, h = at
    return (f'<draw:frame draw:style-name="{style}" svg:x="{x}pt" svg:y="{y}pt" svg:width="{w}pt" svg:height="{h}pt" {attributes}>'
            f"<draw:text-box>{p(content)}</draw:text-box></draw:frame>")


def slides(*pages, styles="", master="", layers=""):
    inside = "".join(page if page.startswith("<draw:page") else f'<draw:page draw:master-page-name="M">{page}</draw:page>' for page in pages)
    return odf(inside, styles, kind="presentation", masters=layers + f'<style:master-page style:name="M" style:page-layout-name="L" '
                                                                    f'draw:style-name="Back">{master}</style:master-page>')


DARK = ostyle("Dark", "graphic", graphic='draw:fill="solid" draw:fill-color="#102040"')


@pytest.mark.parametrize("page, kind, level", [
    (frame(span("W")), MATCHES, "high"),
    (frame(SECRET, (-400, 100, 300, 50)), "object placed off the slide", "high"),
    (frame(SECRET, (100, 600, 300, 50)), "object placed off the slide", "high"),
    (frame(SECRET, attributes='draw:layer="Gone"'), "hidden object", "high"),
    ('<draw:g draw:layer="Gone">' + frame(SECRET) + "</draw:g>", "hidden object", "high"),
    (frame(SECRET) + '<draw:rect draw:style-name="Dark" svg:x="90pt" svg:y="90pt" svg:width="400pt" svg:height="90pt"/>',
     "text covered by another object", "medium"),
])
def test_hidden_text_on_a_slide(page, kind, level):
    layers = '<draw:layer-set><draw:layer draw:name="Gone" draw:display="none"/></draw:layer-set>'
    report = scan(slides(frame("Shown", (0, 0, 90, 20)) + page, styles=WHITE + DARK, layers=layers), "file.odp")
    assert found(report) == [(level, kind, SECRET)]


@pytest.mark.parametrize("page, styles, master", [
    (frame(span("W")), ostyle("Back", "drawing-page", drawing_page='draw:fill="solid" draw:fill-color="#102040"'), ""),
    (frame(span("W")), ostyle("Back", "drawing-page", drawing_page='draw:fill="bitmap"'), ""),
    (frame(span("W"), style="Dark"), "", ""),
    ('<draw:rect draw:style-name="Dark" svg:x="90pt" svg:y="90pt" svg:width="400pt" svg:height="90pt"/>' + frame(span("W")), "", ""),
    (frame(span("W")), "", '<draw:rect draw:style-name="Dark" svg:x="0pt" svg:y="0pt" svg:width="960pt" svg:height="540pt"/>'),
    ('<draw:frame svg:x="0pt" svg:y="0pt" svg:width="960pt" svg:height="540pt"><draw:image/></draw:frame>' + frame(span("W")), "", ""),
])
def test_white_text_on_something_dark_is_fine(page, styles, master):
    report = scan(slides(page, styles=WHITE + DARK + styles, master=master), "file.odp")
    assert report.findings == [] and report.visible == [SECRET]


def test_hidden_slides_and_speaker_notes():
    styles = ostyle("Gone", "drawing-page", drawing_page='presentation:visibility="hidden"')
    notes = f'<presentation:notes><draw:frame presentation:class="notes"><draw:text-box>{p(SECRET)}</draw:text-box></draw:frame></presentation:notes>'
    report = scan(slides(frame("Shown") + notes, f'<draw:page draw:style-name="Gone">{frame("Not shown")}</draw:page>', styles=styles), "file.odp")
    assert [(f.kind, f.where, f.text) for f in report.findings] == [("speaker notes", "slide 1", SECRET), ("hidden slide", "slide 2", "Not shown")]
    assert report.visible == ["Shown"]


# ---------------------------------------------------------------- Workbooks

def cell(content, attributes=""):
    return f'<table:table-cell office:value-type="string" {attributes}>{p(content) if content else ""}</table:table-cell>'


def sheet(*rows, attributes="", before=""):
    lines = "".join(row if row.startswith("<table:table-row") else f"<table:table-row>{row}</table:table-row>" for row in rows)
    return f"<table:table {attributes}>{before}{lines}</table:table>"


def book(*sheets, styles=""):
    return odf("".join(sheets), styles, kind="spreadsheet")


HIDE = '<number:text-style style:name="N1"/><number:text-style style:name="N2"><number:text-content/></number:text-style>'


@pytest.mark.parametrize("content, styles, level, kind, where", [
    (sheet(cell("Shown") + cell(SECRET, 'table:style-name="H"')), ostyle("H", "table-cell", text='fo:color="#ffffff"'), "high", MATCHES, "cell B1"),
    (sheet(cell("Shown") + cell(SECRET, 'table:style-name="H"')), HIDE + ostyle("H", "table-cell", 'style:data-style-name="N1"'), "high",
     "text hidden by a number format", "cell B1"),
    (sheet(cell("Shown") + f'<table:covered-table-cell office:value-type="string">{p(SECRET)}</table:covered-table-cell>'), "", "high",
     "cell that a merged cell covers", "cell B1"),
    (sheet(cell("Shown") + cell(SECRET, 'table:style-name="H"'), attributes='table:protected="true"'),
     ostyle("H", "table-cell", table_cell='style:cell-protect="hidden-and-protected"'), "high", "cell that the protection of the sheet hides", "cell B1"),
    (sheet(cell("Shown"), f'<table:table-row table:visibility="collapse">{cell(SECRET)}</table:table-row>'), "", "medium", "hidden row", "cell A2"),
    (sheet(cell("Shown") + cell(SECRET), before='<table:table-column/><table:table-column table:visibility="collapse"/>'), "", "medium",
     "hidden column", "cell B1"),
    (sheet(cell("Shown"), '<table:table-row table:number-rows-repeated="5000"><table:table-cell/></table:table-row>', cell(SECRET)), "", "medium",
     "cell far away from the others", "cell A5002"),
    (sheet(cell("Shown", f'office:string-value="{SECRET}"')), "", "medium", "value that differs from the text in the cell", "cell A1"),
    (sheet(cell("Shown") + cell(SECRET, 'table:style-name="H"')),
     '<style:style style:name="H" style:family="table-cell"><style:map style:apply-style-name="W1"/></style:style>'
     + ostyle("W1", "table-cell", text='fo:color="#ffffff"'), "medium", "text that a rule can hide", "cell B1"),
])
def test_hidden_cells(content, styles, level, kind, where):
    report = scan(book(content, styles=styles), "file.ods")
    assert [(f.level, f.kind, f.where, f.text) for f in report.findings] == [(level, kind, f"sheet 1, {where}", SECRET)]


def test_ordinary_cells_and_hidden_sheets():
    styles = (HIDE + ostyle("Dark", "table-cell", table_cell='fo:background-color="#000080"', text='fo:color="#ffffff"')
              + ostyle("Text", "table-cell", 'style:data-style-name="N2"') + ostyle("Gone", "table", table='table:display="false"'))
    first = sheet(cell("One", 'table:style-name="Dark"') + cell("Two", 'table:style-name="Text"'))
    report = scan(book(first, styles=styles), "file.ods")
    assert report.findings == [] and report.visible == ["One\tTwo"]
    report = scan(book(first, sheet(cell(SECRET), attributes='table:style-name="Gone"'), styles=styles), "file.ods")
    assert found(report) == [("medium", "hidden sheet", SECRET)] and report.visible == ["One\tTwo"]


def test_text_in_a_formula_and_in_an_input_message():
    rules = f'<table:content-validations><table:content-validation><table:help-message table:title="T">{p(SECRET)}</table:help-message>' \
            "</table:content-validation></table:content-validations>"
    report = scan(book(rules, sheet(cell("0", f'table:formula="of:=LEN(&quot;{LONG}&quot;)"'))), "file.ods")
    assert found(report) == [("medium", "text inside a formula", LONG), ("info", "input message", f"T {SECRET}")]


# ---------------------------------------------------------------- The file

def test_a_document_that_is_a_single_xml_file():
    data = (f"<?xml version='1.0'?><office:document {ONS}><office:automatic-styles>{WHITE}</office:automatic-styles><office:body><office:text>"
            f"{p('Shown ' + span('W'))}</office:text></office:body></office:document>").encode()
    for name in ("file.fodt", "file.xml", "file.txt"):
        report = scan(data, name)
        assert found(report) == [("high", MATCHES, SECRET)] and report.visible == ["Shown "]


def test_properties_macros_pictures_and_external_content():
    report = scan(odf(p('Shown<draw:frame><draw:image xlink:href="https://example.com/a.png"/></draw:frame>'), extra={
        "meta.xml": f"<office:document-meta {ONS}><office:meta><dc:title>Title</dc:title><dc:description>{LONG}</dc:description>"
                    f'<meta:user-defined meta:name="N">{LONG}</meta:user-defined></office:meta></office:document-meta>',
        "Basic/Standard/M.xml": '<script:module xmlns:script="http://openoffice.org/2000/script">Sub Main</script:module>',
        "Pictures/a.png": BINARY, "Object 1": b"\xd0\xcf\x11\xe0\0\0"}))
    assert [(f.level, f.kind) for f in report.findings] == [
        ("medium", "external reference"), ("info", "document property"), ("medium", "document property"), ("medium", "custom document property"),
        ("high", "macros"), ("medium", "embedded files"), ("info", "pictures")]


def test_documents_and_files_inside_the_package():
    inner = odf(p(span("W")), WHITE)
    content = zipfile.ZipFile(io.BytesIO(inner)).read("content.xml")
    [finding] = scan(odf(p("Shown"), extra={"Object 1/content.xml": content})).findings
    assert (finding.kind, finding.where) == (MATCHES, "embedded document 1, body, paragraph 1")
    reports = scan_bytes(odf(p("Shown"), extra={"notes/a.docx": docx(para(run(SECRET, "<w:vanish/>"))), "b.html": f"<p hidden>{SECRET}</p>",
                                               "Pictures/c.txt": "Plain text"}), "a.odt")
    assert [(r.name, [f.text for f in r.findings if f.level != "info"]) for r in reports] == [
        ("a.odt", []), ("a.odt!notes/a.docx", [SECRET]), ("a.odt!b.html", [SECRET]), ("a.odt!Pictures/c.txt", [])]


@pytest.mark.parametrize("data, why", [
    (archive({"mimetype": "application/vnd.oasis.opendocument.text", "content.xml": "<a/>"}), "no document text found in it"),
    (archive({"mimetype": "application/vnd.oasis.opendocument.text", "content.xml": "<a"}), "damaged or unusual file (ParseError)"),
    (odf(p("Shown"), extra={"META-INF/manifest.xml": "<m><encryption-data/></m>"}), "password protected"),
])
def test_files_that_cannot_be_checked(data, why):
    assert scan_bytes(data, "a.odt")[0].not_checked == why


@pytest.mark.parametrize("body, styles", [
    ('<text:span text:style-name="W">' * 5000 + SECRET + "</text:span>" * 5000, WHITE),
    (span("W", "a ") * 20_000, WHITE),
    ("x", "".join(ostyle(f"S{i}", "text", f'style:parent-style-name="S{i + 1}"') for i in range(20_000))),
    ("x", ostyle("S1", "text", 'style:parent-style-name="S2"') + ostyle("S2", "text", 'style:parent-style-name="S1"')),
    ('<text:s text:c="999999999"/>' * 1000, ""),
])
def test_unusual_files_do_not_stall_the_scan(body, styles):
    started = time.perf_counter()
    scan(odf(p(body), styles))
    assert time.perf_counter() - started < 10
