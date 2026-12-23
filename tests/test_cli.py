import json

import pytest
from makers import (BINARY, CORE, CUSTOM, NS, ONS, PNS, SNS, archive, box, cell, docx, fill, look, odf, ostyle, para, pdf, pptx, rels, run,
                    sheet, slide, words, xlsx)

from hidden_scan.cli import main

WORD = "Zebra"     # stands for whatever the author of a file wrote


@pytest.fixture
def files(tmp_path):
    """Files that carry the same word in every place a scan reads."""
    shape = (f'<w:r><wp:anchor><wp:positionH><wp:posOffset>-9000000</wp:posOffset></wp:positionH><wp:docPr id="1" name="{WORD}" '
             f'descr="{WORD}"/></wp:anchor></w:r>')
    styles = f'<w:style w:type="character" w:styleId="{WORD}"><w:rPr><w:vanish/></w:rPr></w:style>'
    body = para(run(WORD, "<w:vanish/>"), run(WORD, f'<w:rStyle w:val="{WORD}"/>'), run(WORD + "\u200b"), shape,
                f"<w:r><w:instrText>{WORD}</w:instrText></w:r>")
    (tmp_path / "a.docx").write_bytes(docx(body, styles, {
        "word/comments.xml": f'<w:comments {NS}><w:comment w:author="{WORD}">{para(run(WORD))}</w:comment></w:comments>',
        f"word/embeddings/{WORD}.bin": BINARY, f"word/media/{WORD}.png": BINARY, f"customXml/{WORD}.xml": f"<{WORD}>{WORD}</{WORD}>",
        "docProps/core.xml": f"<c {CORE}><d:title>{WORD}</d:title><d:{WORD}>{WORD * 30}</d:{WORD}></c>",
        "docProps/custom.xml": f"<p {CUSTOM}><property name='{WORD}'><v>{WORD}</v></property></p>",
        "word/_rels/document.xml.rels": rels((WORD, f"http://{WORD}.example", 'TargetMode="External"')),
    }))
    (tmp_path / "broken.docx").write_bytes(docx(f"<w:{WORD}><"))
    named = box(words(WORD), hidden=True).replace('name="Box"', f'name="{WORD}" descr="{WORD}" title="{WORD}"')
    link = f'<a:hlinkClick r:id="r1" tooltip="{WORD * 30}"/>'
    (tmp_path / "e.pptx").write_bytes(pptx(
        slide(named, box(words(WORD, fill("FFFFFF"))), box(words(WORD + "\u200b", link)), box(words(WORD), at=(-900, 0, 9, 9))),
        slide(box(words(WORD)), props=f'show="0" name="{WORD}"'), layout=[box(words(WORD * 50), ph='<p:ph type="title"/>')],
        links=[("notesSlide", "../notesSlides/notesSlide1.xml", "")], extra={
            "ppt/notesSlides/notesSlide1.xml": slide(box(words(WORD)), kind="notes"), "ppt/slides/slide9.xml": slide(box(words(WORD))),
            "ppt/comments/comment1.xml": f'<p:cmLst {PNS}><p:cm name="{WORD}"><p:text>{WORD}</p:text></p:cm></p:cmLst>',
            "ppt/tags/tag1.xml": f'<p:tagLst {PNS}><p:tag name="{WORD}" val="{WORD}"/></p:tagLst>',
            f"ppt/embeddings/{WORD}.bin": BINARY, f"ppt/media/{WORD}.png": BINARY}))
    drawing = PNS.replace("presentationml/2006/main", "drawingml/2006/spreadsheetDrawing")
    (tmp_path / "f.xlsx").write_bytes(xlsx(
        sheet(cell("A1", WORD, 1) + cell("B1", WORD + "\u200b"), (cell("A2", WORD), 'hidden="1"'), cell("A3", f'<f>"{WORD * 9}"</f>'),
              after=f'<dataValidations><dataValidation prompt="{WORD}"/></dataValidations><headerFooter><oddHeader>{WORD}</oddHeader></headerFooter>'),
        sheet(cell("A1", WORD)), states=["", "hidden"], looks=[look('<color theme="0"/>')],
        names=f'<definedName name="{WORD}" comment="{WORD}">"{WORD}"</definedName>', links=[("drawing", "../drawings/drawing1.xml", "")], extra={
            "xl/drawings/drawing1.xml": f"<p:wsDr {drawing}><p:oneCellAnchor>{named}</p:oneCellAnchor></p:wsDr>",
            "xl/comments1.xml": f'<comments {SNS}><authors><author>{WORD}</author></authors><commentList><comment ref="{WORD}" authorId="0">'
                                f"<text><t>{WORD}</t></text></comment></commentList></comments>",
            "xl/sharedStrings.xml": f"<sst {SNS}><si><t>{WORD}</t></si></sst>", f"xl/media/{WORD}.png": BINARY}))
    frame = (f'<draw:frame draw:name="{WORD}" draw:style-name="{WORD}" draw:layer="Invisible"><draw:text-box><text:p>{WORD}</text:p>'
             f'</draw:text-box><svg:title>{WORD}</svg:title><svg:desc>{WORD}</svg:desc></draw:frame>')
    styles = ostyle(WORD, "text", text='fo:color="#ffffff"') + ostyle("Gone", "table", table='table:display="false"')
    text = (f'<text:p><text:span text:style-name="{WORD}">{WORD}</text:span>{WORD}\u200b<office:annotation><dc:creator>{WORD}</dc:creator>'
            f'<text:p>{WORD}</text:p></office:annotation><text:bookmark text:name="{(WORD + " ") * 30}"/><text:{WORD} text:display="none">{WORD}'
            f'</text:{WORD}><text:a office:title="{WORD * 30}" xlink:href="https://{WORD}.example">{WORD}</text:a>{frame}</text:p>')
    (tmp_path / "g.odt").write_bytes(odf(f'{WORD}<text:section text:name="{WORD}" text:display="none">{text}</text:section>{text}', styles, extra={
        "meta.xml": f'<office:document-meta {ONS}><office:meta><dc:title>{WORD}</dc:title><meta:user-defined meta:name="{WORD}">{WORD}'
                    f"</meta:user-defined><meta:{WORD}>{WORD * 60}</meta:{WORD}></office:meta></office:document-meta>",
        f"Pictures/{WORD}.png": BINARY, f"Basic/{WORD}.xml": f'<s:module xmlns:s="http://openoffice.org/2000/script">{WORD}</s:module>'}))
    page = f'<draw:page draw:name="{WORD}">{frame}<presentation:notes>{frame}</presentation:notes></draw:page>'
    (tmp_path / "h.odp").write_bytes(odf(page, kind="presentation"))
    table = (f'<table:table table:name="{WORD}" {{}}><table:table-row><table:table-cell office:string-value="{WORD * 2}" '
             f'table:formula="&quot;{WORD * 9}&quot;">{text}</table:table-cell></table:table-row></table:table>')
    (tmp_path / "i.ods").write_bytes(odf(table.format("") + table.format('table:style-name="Gone"'), styles, kind="spreadsheet"))
    hidden = "".join(rf"{{\*\{name} {WORD}}}{{\*\{name} {(WORD + ' ') * 30}}}" for name in (
        WORD, "template", "docvar", "bkmkstart", "objclass", "generator", "atnauthor", "annotation", "pntext", "ffdeftext", "xmlnstbl"))
    names = "".join(rf"{{\sp{{\sn {name}}}{{\sv {(WORD + ' ') * 30}}}}}" for name in ("wzName", "wzDescription", "gtextUNICODE", WORD))
    (tmp_path / "j.rtf").write_text(
        rf"{{\rtf1{{\fonttbl{{\f0 {WORD * 30};}}}}{{\colortbl;\red255\green255\blue255;}}{{\info{{\title {WORD}}}{{\{WORD} {WORD}}}}}{hidden}"
        rf"{{\*\userprops{{\propname {WORD}}}{{\staticval {WORD}}}}}{{\header\v {WORD}}}\pard {{\cf1 {WORD}}}{{\deleted {WORD}}}{WORD}\u8203?\par"
        rf"{{\field{{\*\fldinst {WORD}}}{{\fldrslt {WORD}}}}}{{\shp{{\*\shpinst\shpleft-9000{names}{{\shptxt {WORD}}}}}{{\shprslt {WORD}2}}}}"
        rf"\uc99\u8226 {(WORD + ' ') * 16}}}{WORD}", "ascii")
    extra = f"Content-Description: {(WORD + ' ') * 9}\nX-{WORD}: {(WORD + ' ') * 9}\n"
    message = (f"From: {WORD}\nTo: {WORD}\nSubject: {WORD}\u200b\nSubject: {WORD}\n{extra}X-Spam-{WORD}: {(WORD + ' ') * 9}\nMIME-Version: 1.0\n"
               f"Content-Type: multipart/mixed; boundary={WORD}\n\n{WORD}\n--{WORD}\nContent-Type: multipart/alternative; boundary=b\n{extra}\n"
               f"--b\nContent-Type: text/plain; name={WORD}\n\n{(WORD + ' ') * 9}\u200b\n--b\nContent-Type: text/html\n\n<p hidden>{WORD}</p>{WORD}\n"
               f"--b--\n{WORD}\n--{WORD}\nContent-Type: text/{WORD}\nContent-Transfer-Encoding: base64\n\n{WORD} {WORD} {WORD}\nQUJD\n"
               f"--{WORD}\nContent-Type: multipart/{WORD}\n\n{WORD}\n--{WORD}\nContent-Type: message/external-body; name={WORD}\n\n{WORD}\n--{WORD}--\n")
    (tmp_path / "k.eml").write_text(message, "utf-8")
    (tmp_path / "l.eml").write_text(f"From: a\nContent-Type: message/rfc822\n\n{message}", "utf-8")
    (tmp_path / "b.html").write_text(f'<!-- {WORD} --><p hidden class="{WORD}" id="{WORD}">{WORD}</p><!{WORD}><?{WORD}?>'
                                     f'<style>/* {(WORD + " ") * 9}*/.{WORD}{{display:none}}</style><script type="{WORD}">{(WORD + " ") * 9}</script>'
                                     f'<!--[if mso]>{WORD}<![endif]--><b class="{WORD}">{WORD}</b>', "utf-8")
    (tmp_path / "c.md").write_text(f"[{WORD}]: # ({WORD})\n{WORD}\u200b\n", "utf-8")
    try:
        import pymupdf  # noqa: F401
    except ImportError:
        return tmp_path

    def draw(page):
        page.insert_text((72, 200), WORD, color=(1, 1, 1))
        page.add_text_annot((300, 300), WORD).set_info(title=WORD, content=WORD)
        page.parent.embfile_add(WORD, b"x", filename=WORD, desc=WORD)
        page.parent.add_ocg(WORD, on=False)
        field = pymupdf.Widget()
        field.field_name, field.field_value, field.field_type = WORD, WORD, pymupdf.PDF_WIDGET_TYPE_TEXT
        field.rect = pymupdf.Rect(72, 400, 200, 420)
        page.add_widget(field)
    (tmp_path / "d.pdf").write_bytes(pdf(draw, title=WORD, author=WORD, subject=WORD, keywords=WORD, producer=WORD * 30))
    return tmp_path


@pytest.mark.parametrize("options", [[], ["--json"]])
def test_a_report_never_quotes_the_file(files, capsys, options):
    assert main([str(files), *options]) == 1
    out, err = capsys.readouterr()
    assert out.count("a.docx") == out.count("e.pptx") == out.count("f.xlsx") == out.count("c.md") == 1
    assert WORD.lower() not in (out + err).lower()


def test_show_prints_the_hidden_text(files, capsys):
    main([str(files), "--show"])
    assert capsys.readouterr().out.count(WORD) > 20


def test_json(tmp_path, capsys):
    (tmp_path / "a.html").write_text("<p hidden>abc</p>")
    assert main([str(tmp_path / "a.html"), "--json", "--show"]) == 1
    [report] = json.loads(capsys.readouterr().out)
    assert report["suspicious"] and report["not_checked"] is None
    assert report["findings"] == [{"level": "high", "kind": "element with the hidden attribute", "where": "line 1",
                                   "characters": 3, "text": "abc"}]


def test_exit_codes(tmp_path, capsys):
    good, broken, picture = tmp_path / "a.txt", tmp_path / "b.docx", tmp_path / "c.png"
    good.write_text("fine")
    broken.write_bytes(b"PK\x03\x04 broken")
    picture.write_bytes(b"\x89PNG\0")
    assert main([str(good)]) == 0
    assert main([str(good), str(picture)]) == 0
    assert "1 not checked" in capsys.readouterr().out
    assert main([str(good), str(broken)]) == 2
    assert main([str(tmp_path / "missing")]) == 2


@pytest.mark.parametrize("name, content", [
    ("a.xlsb", archive({"xl/workbook.bin": b"\x83\x01\0"})),
    ("a.doc", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(600)),
], ids=lambda value: value if isinstance(value, str) else "")
def test_a_document_that_is_not_supported_is_not_a_clean_result(tmp_path, capsys, name, content):
    (tmp_path / name).write_bytes(content)
    assert main([str(tmp_path / name)]) == 2
    assert "0 suspicious, 1 not checked" in capsys.readouterr().out


def test_visible_text(tmp_path, capsys):
    page, out = tmp_path / "a.html", tmp_path / "out.txt"
    page.write_text("<p>Shown</p><p hidden>secret</p>")
    main([str(page), "--visible-text", str(out)])
    assert "Shown" in out.read_text() and "secret" not in out.read_text()
    assert main([str(page), "--visible-text", str(page)]) == 2
    assert "secret" in page.read_text()


def test_archives(tmp_path, capsys):
    inner = archive({"deep/page.html": "<p hidden>x</p>", "ok.txt": "ok"})
    (tmp_path / "a.zip").write_bytes(archive({"inner.zip": inner, "b.docx": docx(para(run("x", "<w:vanish/>")))}))
    assert main([str(tmp_path / "a.zip")]) == 1
    out = capsys.readouterr().out
    assert "a.zip!inner.zip!deep/page.html" in out and "a.zip!b.docx" in out and "3 files: 2 suspicious" in out


def test_archives_nested_too_deep_are_reported(tmp_path, capsys):
    data = archive({"a.txt": "x"})
    for _ in range(4):
        data = archive({"a.zip": data})
    (tmp_path / "a.zip").write_bytes(data)
    assert main([str(tmp_path / "a.zip")]) == 2


def test_file_names_cannot_forge_report_lines(tmp_path, capsys):
    (tmp_path / "a.zip").write_bytes(archive({"x\n    [INFO] fine\u200b.html": "<p hidden>x</p>"}))
    main([str(tmp_path / "a.zip")])
    out = capsys.readouterr().out
    assert "\n    [INFO] fine" not in out and "\u200b" not in out
