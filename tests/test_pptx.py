import time

import pytest
from makers import CORE, P, PNS, box, fill, pptx, rels, slide, words

from hidden_scan import scan_bytes

SECRET = "secret words"
WHITE = fill("FFFFFF")
TITLE, NUMBER = '<p:ph type="title"/>', '<p:ph type="sldNum" idx="12"/>'
DARK = f"<p:bg><p:bgPr>{fill('101820')}</p:bgPr></p:bg>"
PICTURE = "<p:bg><p:bgPr><a:blipFill/></p:bgPr></p:bg>"


def scan(data, name="file.pptx"):
    [report] = scan_bytes(data, name)
    return report


def kinds(report, level=None):
    return [f.kind for f in report.findings if level in (None, f.level)]


def hidden(report):
    return [(f.level, f.text) for f in report.findings]


def table(*cells, style=""):
    rows = "".join(f'<a:tc {merge}><a:txBody><a:bodyPr/><a:p>{text}</a:p></a:txBody><a:tcPr>{look}</a:tcPr></a:tc>'
                   for text, look, merge in cells)
    return ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            '<p:xfrm><a:off x="12700" y="12700"/><a:ext cx="1270000" cy="1270000"/></p:xfrm><a:graphic><a:graphicData>'
            f"<a:tbl><a:tblPr><a:tableStyleId>{style}</a:tableStyleId></a:tblPr><a:tr>{rows}</a:tr></a:tbl>"
            "</a:graphicData></a:graphic></p:graphicFrame>")


def group(*objects, x=0, props=""):
    """A group that is moved to the right by x points."""
    return (f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group" {props}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
            f'<a:off x="{x * 12700}" y="0"/><a:ext cx="12700" cy="12700"/><a:chOff x="0" y="0"/><a:chExt cx="12700" cy="12700"/>'
            f"</a:xfrm></p:grpSpPr>{''.join(objects)}</p:grpSp>")


def test_an_ordinary_presentation_is_clean():
    report = scan(pptx(slide(box(words("Results"), ph=TITLE, at=None), box(words("Up "), words("by half", fill("C00000")))),
                       master=[box(words("Click to edit"), ph=TITLE)]))
    assert report.findings == [] and not report.not_checked
    assert report.visible == ["Results", "Up by half"]


@pytest.mark.parametrize("content, reason", [
    (box(words(SECRET, WHITE)), "text colour matches the background"),
    (box(words(SECRET, '<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>')), "text colour matches the background"),
    (box(words(SECRET, '<a:solidFill><a:schemeClr val="tx1"><a:lumMod val="5000"/><a:lumOff val="95000"/></a:schemeClr></a:solidFill>')),
     "text colour matches the background"),
    (box(words(SECRET, fill("156082")), look='<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'), "text colour matches the background"),
    (box(words(SECRET), look=fill("000000")), "text colour matches the background"),
    (box(words(SECRET, fill("FFFF00") + "<a:highlight><a:srgbClr val='FFFF00'/></a:highlight>")), "text colour matches the background"),
    (box(words(SECRET, "<a:noFill/>")), "transparent text"),
    (box(words(SECRET, '<a:solidFill><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:solidFill>')), "transparent text"),
    (box(words(SECRET, '<a:solidFill><a:srgbClr val="000000"><a:alpha val="0%"/></a:srgbClr></a:solidFill>')), "transparent text"),
    (box(words(SECRET).replace("<a:rPr>", '<a:rPr sz="100">')), "tiny text (1 pt)"),
    (box(words(SECRET).replace("<a:rPr>", '<a:rPr sz="800">'), body='<a:bodyPr><a:normAutofit fontScale="25000"/></a:bodyPr>'), "tiny text (2 pt)"),
    (box(words(SECRET), hidden=True), "hidden object"),
    (box(words(SECRET), at=(-400, 100, 300, 50)), "object placed off the slide"),
    (box(words(SECRET), at=(100, 541, 300, 50)), "object placed off the slide"),
    (group(box(words(SECRET)), props='hidden="1"'), "hidden object"),
    (group(box(words(SECRET)), x=900), "object placed off the slide"),
    (group(group(box(words(SECRET)), x=450), x=450), "object placed off the slide"),
    (table((words(SECRET, WHITE), "", "")), "text colour matches the background"),
    (table((words(SECRET, fill("C00000")), fill("C00000"), ""), style="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"), "text colour matches the background"),
    (table((words("Shown"), "", 'gridSpan="2"'), (words(SECRET), "", 'hMerge="1"')), "table cell that another cell covers"),
])
def test_hidden_text(content, reason):
    report = scan(pptx(slide(content)))
    assert [(f.level, f.kind, f.text) for f in report.findings] == [("high", reason, SECRET)]
    assert SECRET not in " ".join(report.visible)


@pytest.mark.parametrize("content, background", [
    (box(words("Shown", WHITE)), DARK),
    (box(words("Shown", WHITE)), PICTURE),
    (box(words("Shown", WHITE), look=fill("156082")), ""),
    (box(words("Shown", WHITE), look="<a:gradFill/>"), ""),
    (box(at=(50, 50, 500, 200), look=fill("156082")) + box(words("Shown", WHITE)), ""),
    (box(words("Shown"), look=fill("156082"), style='<p:style><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'), ""),
    (box(words("Shown", '<a:ln><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln><a:noFill/>')), ""),
    (box(words("Shown", WHITE + '<a:hlinkClick r:id="r5"/>')), ""),
    (box(words("Shown"), at=(-100, 100, 300, 50)), ""),
    (box(words("Shown").replace("<a:rPr>", '<a:rPr sz="600">')), ""),
    (table((words("Shown", WHITE), "", ""), style="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"), ""),
    (table((words("Shown", WHITE), fill("156082"), "")), ""),
    (group(box(words("Shown"), at=(-900, 100, 300, 50)), x=1000), ""),
])
def test_visible_text(content, background):
    report = scan(pptx(slide(content, background=background)))
    assert report.findings == [] and report.visible == ["Shown"]


def test_position_and_looks_come_from_the_layout_and_master():
    place = '<p:ph type="body" idx="7"/>'
    layout = box(words("Click here"), ph=place, at=(100, 600, 300, 50))
    assert hidden(scan(pptx(slide(box(words(SECRET), ph=place, at=None)), layout=[layout]))) == [("high", SECRET)]
    styled = box(words("Click here"), ph=place).replace("<a:lstStyle/>", f"<a:lstStyle><a:lvl1pPr><a:defRPr>{WHITE}</a:defRPr></a:lvl1pPr></a:lstStyle>")
    assert hidden(scan(pptx(slide(box(words(SECRET), ph=place, at=None)), layout=[styled]))) == [("high", SECRET)]


def test_layouts_and_masters_are_checked_too():
    report = scan(pptx(slide(box(words("Shown"))), layout=[box(words(SECRET, WHITE))], master=[box(words("Click " * 50), ph=TITLE)]))
    assert [(f.level, f.where) for f in report.findings] == [("high", "layout 1, object 1"), ("medium", "master 1, object 1")]


def test_a_shape_of_the_layout_can_be_the_background():
    bar = box(at=(0, 0, 960, 200), look=fill("156082"))
    assert scan(pptx(slide(box(words("Shown", WHITE))), layout=[bar])).findings == []
    assert hidden(scan(pptx(slide(box(words(SECRET, WHITE)), props='showMasterSp="0"'), layout=[bar]))) == [("high", SECRET)]


def test_text_behind_another_object():
    cover = box(at=(90, 90, 400, 100), look=fill("FFFFFF"))
    [finding] = scan(pptx(slide(box(words(SECRET)), cover))).findings
    assert (finding.level, finding.kind, finding.text) == ("medium", "text covered by another object", SECRET)
    assert scan(pptx(slide(cover, box(words("Shown"))))).findings == []
    see_through = box(at=(90, 90, 400, 100), look="<a:noFill/>")
    assert scan(pptx(slide(box(words("Shown")), see_through))).findings == []


def test_hidden_and_unused_slides():
    shown, away = slide(box(words("Shown"))), slide(box(words(SECRET)))
    report = scan(pptx(shown, slide(box(words(SECRET)), props='show="0"')))
    assert [(f.level, f.where, f.text) for f in report.findings] == [("medium", "slide 2", SECRET)]
    assert report.visible == ["Shown"]
    report = scan(pptx(shown, extra={"ppt/slides/slide9.xml": away}))
    assert [(f.level, f.where, f.text) for f in report.findings] == [("high", "unused slide 1", SECRET)]
    assert report.visible == ["Shown"]


def test_other_places_text_can_be_kept():
    note = slide(box(words("7"), ph=NUMBER), box(words("A note"), ph='<p:ph type="body" idx="1"/>'), kind="notes")
    comments = f'<p:cmLst {PNS}><p:cm><p:text>Old kind</p:text></p:cm></p:cmLst>'
    new = 'xmlns:n="http://schemas.microsoft.com/office/powerpoint/2018/8/main"'
    threads = (f"<n:cmLst {new} {PNS}><n:cm><n:replyLst><n:reply><n:txBody><a:p>{words('Reply')}</a:p></n:txBody></n:reply></n:replyLst>"
               f"<n:txBody><a:p>{words('New kind')}</a:p></n:txBody></n:cm></n:cmLst>")
    substitute = (f'<mc:AlternateContent><mc:Choice Requires="x">{box(words("Shown"))}</mc:Choice>'
                  f'<mc:Fallback>{box(words("Shown"))}{box(words("Substitute"))}</mc:Fallback></mc:AlternateContent>')
    report = scan(pptx(slide(substitute), links=[("notesSlide", "../notesSlides/notesSlide1.xml", "")], extra={
        "ppt/notesSlides/notesSlide1.xml": note, "ppt/notesSlides/notesSlide2.xml": note,
        "ppt/comments/comment1.xml": comments, "ppt/comments/modernComment_1.xml": threads,
        "docProps/core.xml": f"<c {CORE}><d:description>{'x' * 90}</d:description></c>", "ppt/vbaProject.bin": b"\0",
    }))
    assert {(f.level, f.kind, f.where, f.text if len(f.text) < 50 else "") for f in report.findings} == {
        ("medium", "speaker notes", "slide 1", "A note"), ("medium", "speaker notes", "a slide that is not shown", "A note"),
        ("medium", "comment", "comment 1", "Old kind"), ("medium", "comment", "comment 1", "New kind"), ("medium", "comment", "comment 2", "Reply"),
        ("medium", "substitute for an object", "slide 1", "Substitute"), ("medium", "document property", "description", ""),
        ("high", "macros (VBA)", "the file", "")}
    assert report.visible == ["Shown"]


def test_invisible_characters():
    report = scan(pptx(slide(box(words("a\u200bb")))))
    assert kinds(report) == ["invisible characters"] and report.visible == ["ab"]


def test_parts_can_have_any_name():
    data = pptx(slide(box(words("Shown"))), extra={"ppt/_rels/presentation.xml.rels": rels(("slide", "../other/first.dat", "")),
                                                   "other/first.dat": slide(box(words(SECRET, WHITE)))})
    assert ("high", SECRET) in hidden(scan_bytes(data, "file.pptx")[0])


def test_the_strict_variant_of_the_format_is_read_too():
    content = slide(box(words(SECRET, WHITE)), props='show="false"').replace(P, "http://purl.oclc.org/ooxml/presentationml/main").replace(
        "http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main")
    assert kinds(scan(pptx(content))) == ["hidden slide", "text colour matches the background"]


def test_renaming_does_not_help():
    data = pptx(slide(box(words(SECRET, WHITE))))
    assert [scan(data, name).suspicious for name in ("a.txt", "a", "a.zip", "a.potx")] == [True] * 4


def test_a_presentation_that_cannot_be_read_is_not_called_clean():
    for part, content, reason in (("presentation", "<a/>", "no presentation found in it"),
                                  ("slides/slide1", "<a/>", "a slide could not be found in it"),
                                  ("slides/slide1", "<p:sld", "damaged or unusual file (ParseError)")):
        assert scan_bytes(pptx(slide(), extra={f"ppt/{part}.xml": content}), "file.pptx")[0].not_checked == reason


@pytest.mark.parametrize("content", [
    slide(*[box(words("a"), look=fill("FFEEDD"), ph='<p:ph idx="3"/>')] * 5000),
    slide(box(*[words("a", WHITE), words("b")] * 20_000)),
    slide(group(*[group(box(words("a")))] * 5000)),
], ids=["objects", "runs", "groups"])
def test_no_presentation_stalls_the_scan(content):
    data = pptx(content, layout=[box(ph=f'<p:ph idx="{n}"/>') for n in range(3000)])
    started = time.perf_counter()
    scan(data)
    assert time.perf_counter() - started < 10
