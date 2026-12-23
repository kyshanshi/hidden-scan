import time

import pytest
from makers import CORE, PNS, S, SNS, box, cell, fill, look, sheet, words, xlsx

from hidden_scan import scan_bytes

SECRET = "secret words"
WHITE = '<color rgb="FFFFFFFF"/>'
MATCHES = "text colour matches the background"


def scan(data, name="file.xlsx"):
    [report] = scan_bytes(data, name)
    return report


def summary(report):
    return [(f.level, f.kind, f.where, f.text) for f in report.findings]


def drawing(*shapes):
    names = PNS.replace("presentationml/2006/main", "drawingml/2006/spreadsheetDrawing")
    return {"xl/drawings/drawing1.xml": f"<p:wsDr {names}><p:twoCellAnchor>{''.join(shapes)}</p:twoCellAnchor></p:wsDr>"}


def test_an_ordinary_workbook_is_clean():
    rows = cell("A1", "Month") + cell("B1", "Sales"), cell("A2", "May") + cell("B2", "<v>12.5</v>"), cell("A3", "<v>46000</v>", 1)
    report = scan(xlsx(sheet(*rows), looks=[look(code="d/m/yyyy")]))
    assert report.findings == [] and not report.not_checked
    assert report.visible == ["Month\tSales", "May\t12.5", "2025-12-09"]


@pytest.mark.parametrize("style, reason", [
    (look(WHITE), MATCHES),
    (look('<color theme="0"/>'), MATCHES),
    (look('<color theme="1" tint="0.98"/>'), MATCHES),
    (look('<color indexed="9"/>'), MATCHES),
    (look('<color rgb="FFC00000"/>', 'rgb="FFC00000"'), MATCHES),
    (look("", 'indexed="64"'), MATCHES),
    (look('<color rgb="FF156082"/>', 'theme="4"'), MATCHES),
    (look('<sz val="1"/>'), "tiny text (1 pt)"),
    (look(code=";;;"), "text hidden by a number format"),
    (look(code="0;-0;0;&quot;-&quot;"), "text hidden by a number format"),
])
def test_hidden_text(style, reason):
    report = scan(xlsx(sheet(cell("A1", "Shown") + cell("B1", SECRET, 1)), looks=[style]))
    assert summary(report) == [("high", reason, "sheet 1, cell B1", SECRET)] and report.visible == ["Shown"]


@pytest.mark.parametrize("style", [
    look(WHITE, 'rgb="FF156082"'), look(WHITE, 'theme="4" tint="-0.25"'), look(WHITE, 'theme="99"'), look('<color auto="1"/>'),
    look('<sz val="6"/>'), look(code="0;-0;0;@"), look(code="[Red]0;@"), look('<color theme="1"/>', 'indexed="65"'),
])
def test_visible_text(style):
    report = scan(xlsx(sheet(cell("A1", "Shown", 1)), looks=[style]))
    assert report.findings == [] and report.visible == ["Shown"]


def test_part_of_a_cell():
    pieces = "<r><t>Shown </t></r><r><rPr><color rgb='FFFFFFFF'/></rPr><t>secret</t></r><r><rPr><sz val='1'/></rPr><t>words</t></r>"
    report = scan(xlsx(sheet('<c r="A1" t="s"><v>0</v></c>'), extra={"xl/sharedStrings.xml": f"<sst {SNS}><si>{pieces}</si></sst>"}))
    assert [(f.kind, f.text) for f in report.findings] == [(MATCHES, "secret"), ("tiny text (1 pt)", "words")]
    assert report.visible == ["Shown "]


def test_many_cells_give_one_line():
    report = scan(xlsx(sheet(*[cell(f"A{n}", SECRET, 1) for n in range(1, 9)]), looks=[look(WHITE)]))
    [finding] = report.findings
    assert finding.where == "sheet 1, cells A1, A2, A3, A4, A5 and 3 more" and finding.text.count(SECRET) == 8


def test_hidden_rows_columns_and_sheets():
    columns = '<cols><col min="2" max="3" hidden="1"/></cols>'
    first = sheet(cell("A1", "Shown") + cell("B1", "in a column"), (cell("A2", "in a row"), 'hidden="1"'),
                  (cell("A3", "in a flat row"), 'ht="0.5" customHeight="1"'), before=columns)
    others = sheet(cell("A1", "second")), sheet(cell("A1", "third"))
    report = scan(xlsx(first, *others, states=["", "hidden", "veryHidden"], extra={"xl/worksheets/sheet9.xml": sheet(cell("A1", "ninth"))}))
    assert summary(report) == [
        ("medium", "hidden column", "sheet 1, cell B1", "in a column"),
        ("medium", "hidden row", "sheet 1, cells A2, A3", "in a row\nin a flat row"),
        ("medium", "hidden sheet", "sheet 2", "second"),
        ("high", "hidden sheet that Excel does not list", "sheet 3", "third"),
        ("high", "sheet that is not part of the workbook", "unused sheet 1", "ninth")]
    assert report.visible == ["Shown"]


def test_merged_and_far_away_cells():
    rows = cell("A1", "Shown") + cell("B1", SECRET), cell("A900", "below"), cell("BZ901", "right")
    report = scan(xlsx(sheet(*rows, after='<mergeCells><mergeCell ref="A1:C2"/></mergeCells>')))
    assert summary(report) == [("high", "cell that a merged cell covers", "sheet 1, cell B1", SECRET),
                               ("medium", "cell far away from the others", "sheet 1, cells A900, BZ901", "below\nright")]


def test_rules_and_tables_make_the_background_uncertain():
    rule = '<conditionalFormatting sqref="A1:B9"><cfRule type="expression" dxfId="0"/></conditionalFormatting>'
    blue = "<dxf><fill><patternFill><bgColor rgb='FF156082'/></patternFill></fill></dxf>"
    [finding] = scan(xlsx(sheet(cell("A1", SECRET, 1), after=rule), looks=[look(WHITE)], rules=[blue])).findings
    assert (finding.level, finding.kind, finding.note) == ("medium", MATCHES, "a rule for this cell can give it another background")
    table = {"xl/tables/table1.xml": f'<table {SNS} ref="A1:B3"/>'}
    [finding] = scan(xlsx(sheet(cell("A1", SECRET, 1)), looks=[look(WHITE)], links=[("table", "../tables/table1.xml", "")], extra=table)).findings
    assert (finding.level, finding.kind) == ("medium", MATCHES)


@pytest.mark.parametrize("change, hides", [
    (f"<font>{WHITE}</font>", True), ("<numFmt numFmtId='1' formatCode=';;;'/>", True), ("<font><color rgb='FFC00000'/></font>", False),
    (f"<font>{WHITE}</font><fill><patternFill><bgColor rgb='FF156082'/></patternFill></fill>", False),
])
def test_rules_can_hide_text(change, hides):
    rule = '<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0"/></conditionalFormatting>'
    report = scan(xlsx(sheet(cell("A1", "Words"), after=rule), rules=[f"<dxf>{change}</dxf>"]))
    assert [f.kind for f in report.findings] == ["text that a rule can hide"] * hides and report.visible == ["Words"]


def test_shapes_on_a_sheet():
    shapes = [box(words("on white", fill("FFFFFF")), look=fill("FFFFFF")), box(words("hidden"), hidden=True), box(words("Shown")),
              box(words("maybe", fill("FFFFFF")), at=(500, 100, 300, 50))]
    link = [("drawing", "../drawings/drawing1.xml", "")]
    report = scan(xlsx(sheet(cell("A1", "Cell", 1)), looks=[look(WHITE, 'rgb="FF156082"')], links=link, extra=drawing(*shapes)))
    assert summary(report) == [("high", MATCHES, "sheet 1, drawing, object 1", "on white"), ("high", "hidden object", "sheet 1, drawing, object 2", "hidden"),
                               ("medium", MATCHES, "sheet 1, drawing, object 4", "maybe")]
    assert report.visible == ["Cell", "Shown"]


def test_other_places_text_can_be_kept():
    long = "a text of more than forty characters, nothing else"
    after = (f'<dataValidations><dataValidation prompt="Prompt"/></dataValidations><hyperlinks><hyperlink tooltip="{"t" * 101}"/></hyperlinks>'
             "<headerFooter><oddHeader>&amp;L&amp;KFFFFFFWhite</oddHeader><oddFooter>&amp;P / &amp;N</oddFooter></headerFooter>")
    threads = "xmlns='http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'"
    note = "<commentList><comment ref='A1' authorId='0'><text><r><t>{}</t></r></text></comment></commentList>"
    report = scan(xlsx(
        sheet(cell("A1", f'<f>IF(TRUE,5,"{long}")</f><v>5</v>'), after=after),
        names=f'<definedName name="n" comment="Comment">"{long}"</definedName>', extra={
            "xl/comments1.xml": f"<comments {SNS}><authors><author>Someone</author></authors>{note.format('Note')}</comments>",
            "xl/comments2.xml": f"<comments {SNS}><authors><author>tc=1</author></authors>{note.format('Copy: Thread')}</comments>",
            "xl/threadedComments/threadedComment1.xml": f"<ThreadedComments {threads}><threadedComment ref='A1'><text>Thread</text></threadedComment></ThreadedComments>",
            "xl/sharedStrings.xml": f"<sst {SNS}><si><t>Unused</t><rPh sb='0' eb='1'><t>Aid</t></rPh></si></sst>",
            "xl/pivotCache/pivotCacheDefinition1.xml": f"<pivotCacheDefinition {SNS}><sharedItems><s v='Kept'/></sharedItems></pivotCacheDefinition>",
            "xl/macrosheets/sheet1.xml": '<m:macrosheet xmlns:m="http://schemas.microsoft.com/office/excel/2006/main"/>',
            "docProps/core.xml": f"<c {CORE}><d:description>{'x' * 90}</d:description></c>"}))
    assert sorted((f.level, f.kind, f.text) for f in report.findings) == sorted([
        ("medium", "text inside a formula", long), ("info", "input message", "Prompt"), ("medium", "long tooltip of a link", "t" * 101),
        ("high", "white text in a printed header or footer", "White"), ("medium", "text that no cell uses", "Unused"),
        ("info", "reading aid of a cell", "Aid"), ("medium", "text in a defined name", f"Comment\n{long}"), ("medium", "comment", "Thread"),
        ("medium", "comment", "Note"), ("info", "data kept for a pivot table", "Kept"), ("high", "macros (Excel 4.0)", ""),
        ("medium", "document property", "x" * 90)])
    assert report.visible == ["5"]


def test_invisible_characters():
    report = scan(xlsx(sheet(cell("A1", "a\u200bb"))))
    assert [(f.kind, f.where) for f in report.findings] == [("invisible characters", "sheet 1, cell A1")] and report.visible == ["ab"]


def test_the_strict_variant_and_other_names_are_read_too():
    data = xlsx(sheet(cell("A1", SECRET, 1)).replace(S, "http://purl.oclc.org/ooxml/spreadsheetml/main"), looks=[look(WHITE)])
    assert [scan(data, name).suspicious for name in ("a.xlsx", "a.txt", "a", "a.zip", "a.xltm")] == [True] * 5


def test_a_workbook_that_cannot_be_read_is_not_called_clean():
    merges = "<mergeCells>" + '<mergeCell ref="A1:B9999"/>' * 2000 + "</mergeCells>"
    many = sheet(*[cell(f"A{n}", "a") for n in range(1, 4000)], after=merges)
    for part, content, reason in (("workbook.xml", f"<a {SNS}/>", "no workbook found in it"),
                                  ("worksheets/_rels/sheet1.xml.rels", "<a", "damaged or unusual file (ParseError)"),
                                  ("_rels/workbook.xml.rels", "<a/>", "a sheet could not be found in it"),
                                  ("worksheets/sheet1.xml", many, "too many areas of cells in it")):
        assert scan_bytes(xlsx(sheet(), extra={f"xl/{part}": content}), "a.xlsx")[0].not_checked == reason


@pytest.mark.parametrize("content", [
    sheet(*[cell(f"A{n}", "a", 1) + cell(f"B{n}", "b") for n in range(1, 40_000)]),
    sheet(cell("A1", "a"), after="<conditionalFormatting sqref='A1:B2'><cfRule dxfId='0'/></conditionalFormatting>" * 20_000),
    sheet(cell("A1", "<f>" + '"a' * 50_000 + "</f>")),
    sheet(cell("A1", "a"), before="<cols>" + "<col min='1' max='9' hidden='1'/>" * 20_000 + "</cols>"),
], ids=["cells", "rules", "formula", "columns"])
def test_no_workbook_stalls_the_scan(content):
    data = xlsx(content, looks=[look(WHITE)], rules=[f"<dxf><font>{WHITE}</font></dxf>"])
    started = time.perf_counter()
    scan(data)
    assert time.perf_counter() - started < 10
