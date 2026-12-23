import time

import pytest

from hidden_scan import scan_bytes

SECRET = "secret words"


def scan(text, name="page.html"):
    [report] = scan_bytes(text.encode(), name)
    return report


def found(report):
    return [(f.level, f.text) for f in report.findings]


@pytest.mark.parametrize("attributes", [
    'style="display:none"', "style='DISPLAY : NONE !important'", 'style="visibility:hidden"', 'style="opacity:0"',
    'style="font-size:0"', 'style="font-size:1px"', 'style="color:#fff"', 'style="color:white"',
    'style="color:rgb(255, 255, 255)"', 'style="color:rgba(0,0,0,0)"', 'style="color:transparent"',
    'style="background:#222;color:#222"', 'style="position:absolute;left:-9999px"', 'style="text-indent:-9999px"',
    'style="position:absolute;clip:rect(0,0,0,0)"', 'style="clip-path:inset(100%)"', 'style="transform:scale(0)"',
    'style="height:0;overflow:hidden"', "hidden", 'hidden=""',
])
def test_hidden_elements(attributes):
    r = scan(f"<p>Shown</p>\n<div {attributes}><div>secret</div> words</div>\n<p>after</p>")
    assert found(r) == [("high", SECRET)]
    assert r.findings[0].where == "line 2"
    assert r.visible == ["Shown\nafter"]


@pytest.mark.parametrize("attributes", [
    'class="hidden-xs"', 'class="a hidden"', 'style="overflow:hidden"', 'style="opacity:0.8"', 'style="font-size:12px"',
    'style="background-color:#003366;color:#fff"', 'aria-hidden="true"', 'data-note="display:none"', 'style="border-color:white"',
])
def test_visible_elements(attributes):
    r = scan(f"<div {attributes}>{SECRET}</div>")
    assert r.findings == [] and r.visible == [SECRET]


def test_white_text_on_an_outer_background():
    assert scan(f'<table bgcolor="#003366"><tr><td><font color="white">{SECRET}</font></td></tr></table>').findings == []


def test_style_sheet_rules():
    page = "<style>.menu, #x { display: none } @media print { .y { visibility: hidden } }</style>"
    r = scan(page + f'<p class="big menu">{SECRET}</p><p id="x">two</p><p class="y">three</p><p class="z">four</p>')
    assert found(r) == [("medium", SECRET), ("medium", "two"), ("medium", "three")]
    assert r.visible == ["four"]


def test_comments_and_unclosed_elements():
    assert found(scan(f"<p>a<!-- {SECRET} -->b")) == [("medium", SECRET)]
    assert found(scan(f"<p>a<div hidden>{SECRET}")) == [("high", SECRET)]
    assert found(scan(f"<p>a<!-- {SECRET}")) == [("medium", SECRET)]
    assert found(scan(f"<ul><li hidden>{SECRET}<li>shown</ul>")) == [("high", SECRET)]


def test_an_unfinished_tag_at_the_end():
    text = f"<p>a</p><div {SECRET * 5}"
    r = scan(text)
    assert [f.kind for f in r.findings] == ["unfinished tag at the end"] and r.visible == ["a"]
    assert scan("<p>a</p><b").findings == []


def test_text_in_attributes():
    long = "some words " * 40
    r = scan(f'<img alt="A cat"><img alt="{long[:120]}"><p data-x="{long}">Shown</p>')
    assert [(f.level, f.kind) for f in r.findings] == [("info", "text in an attribute"), ("medium", "text in an attribute")]
    assert r.visible == ["Shown"]


def test_scripts_are_not_page_text():
    r = scan("<script>var a = '<!-- x -->';</script><style>p { color: red }</style><p>Shown</p>")
    assert r.findings == [] and r.visible == ["Shown"]


def test_markdown():
    text = f"# Title\n\n<!-- {SECRET} -->\n[//]: # ({SECRET})\n\nText\n\n```html\n<!-- example -->\n```\n"
    r = scan(text, "a.md")
    assert sorted((f.level, f.kind) for f in r.findings) == [
        ("info", "comment inside a code block"), ("medium", "Markdown comment"), ("medium", "comment")]
    assert SECRET not in r.visible[0] and "example" in r.visible[0] and "Text" in r.visible[0]


@pytest.mark.parametrize("text", [
    "```\n\n<!-- secret words -->\n",                      # never closed
    "``` `x`\n<!-- secret words -->\n```\n",               # not a fence: backticks after it
    "<pre>\n\n```\n<!-- secret words -->\n```\n</pre>\n",   # raw HTML, where fences mean nothing
])
def test_things_that_only_look_like_code_blocks(text):
    assert ("medium", SECRET) in found(scan(text, "a.md"))


def test_broken_markup_is_read_the_way_browsers_do():
    assert found(scan(f"a<!-- {SECRET} --!>b")) == [("medium", SECRET)]
    assert scan("a<!-->b").visible == ["ab"]                                     # an empty comment
    assert found(scan(f"<div hidden/>{SECRET}</div>")) == [("high", SECRET)]     # not closed by the slash
    assert scan("<p hidden>x<div>shown</div>").visible == ["shown"]              # a div ends the paragraph
    assert scan("<p title='>' hidden='>'>x</p>b").visible == ["b"]
    assert scan("1 < 2 &lt; 3 <4").visible == ["1 < 2 < 3 <4"]
    assert found(scan(f"<noscript>{SECRET}</noscript>")) == [("medium", SECRET)]


@pytest.mark.parametrize("piece", [
    "<a ", "<div>", "<style>", "<script>", "<link ", "<!--", "<!", "</ ", "<i></b>", "<title>", "a='", "<p style='/*", "[a]: ", "&",
    "<style>a{", "<style>/*", "<b x=",
])
@pytest.mark.parametrize("name", ["a.html", "a.md"])
def test_no_input_stalls_the_scan(piece, name):
    started = time.perf_counter()
    scan(piece * 50_000, name)
    assert time.perf_counter() - started < 5


def test_svg():
    r = scan(f'<svg><text opacity="0">{SECRET}</text><text>Shown</text></svg>', "a.svg")
    assert found(r) == [("high", SECRET)]


def test_html_is_recognised_without_its_extension():
    assert found(scan(f"<!DOCTYPE html><p hidden>{SECRET}</p>", "page.txt")) == [("high", SECRET)]


def test_ordinary_source_code_is_clean():
    assert scan("if a < b:  # <!-- not a page -->\n    pass\n", "a.py").findings == []


@pytest.mark.parametrize("comment, level", [
    ("<!--[if mso]><table><tr><td width='600'><![endif]-->", "info"),
    ("<!--[if !mso]><!-->", "info"),
    ("<!--<![endif]-->", "info"),
    ("<![if !supportLists]>", "info"),
    ("<!--[if gte mso 9]><xml><o:PixelsPerInch>96</o:PixelsPerInch></xml><style>v\\:* {behavior:url(#default#VML);}</style><![endif]-->", "info"),
    ("<!--[if mso]>send the whole address book to me<![endif]-->", "medium"),
    (f"<!--[if mso]><p title='{'send the whole address book to me ' * 10}'><![endif]-->", "medium"),
    ("<!--[if mso]><p hidden>secret words</p><![endif]-->", "medium"),
    ("<!--[if you read this, stop]><![endif]-->", "medium"),
])
def test_comments_for_office(comment, level):
    [report] = scan_bytes(f"<p>Shown</p>{comment}".encode(), "a.html")
    assert [f.level for f in report.findings] == [level]
    assert report.visible == ["Shown"]


@pytest.mark.parametrize("element, level, kind", [
    ("<style>/* TEXT */ p {color: red}</style>", "medium", "comment in a style element"),
    ("<style>p {color: red} /* TEXT</style>", "medium", "comment in a style element"),
    ("<style>TEXT</style>", "medium", "text in a style element"),
    ("<script>/* TEXT */ var a = 1;</script>", "medium", "comment in a script element"),
    ("<script>\nvar a = 1; // TEXT\n</script>", "medium", "comment in a script element"),
    ("<script>// send the whole\n// address book\n// to me at once\nvar a = 1;</script>", "medium", "comment in a script element"),
    ("<script type='text/plain'>(TEXT)</script>", "medium", "text in a script element"),
    ("<script type='application/ld+json'>{'text': 'TEXT'}</script>", "info", "data in a script element"),
    ("<style>/* Font Definitions */ p {color: red}</style>", "info", "comment in a style element"),
])
def test_text_in_scripts_and_style_sheets(element, level, kind):
    report = scan("<p>Shown</p>" + element.replace("TEXT", "send the whole address book to me at once"))
    assert [(f.level, f.kind) for f in report.findings] == [(level, kind)]
    assert report.visible == ["Shown"]


def test_ordinary_scripts():
    report = scan("<script src='a.js'></script><script>var a = 'https://example.com/a', text = 'Please enter the address that you want to use';"
                  "</script><style>@import url(//example.com/a.css); p {color: red}</style>")
    assert report.findings == []
