"""Files that are packed together with a Word document but are not part of it."""
import pytest
from makers import NS, archive, box, cell, docx, para, pptx, run, sheet, slide, words, xlsx

from hidden_scan import scan_bytes

HTML = "<!doctype html><p hidden>secret words</p>"
XHTML = '<html xmlns="http://www.w3.org/1999/xhtml"><p hidden="hidden">secret words</p></html>'
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006"
PNG = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR"


@pytest.mark.parametrize("package", ["mixed.zip", "report.docx"])
@pytest.mark.parametrize("path, content", [
    ("notes.html", HTML),
    ("word/notes.html", HTML),
    ("word/media/notes.html", HTML),
    ("notes.xml", XHTML),
    ("word/notes.xml", XHTML),
    ("second.docx", docx(para(run("secret words", "<w:vanish/>")))),
    ("word/second.docx", docx(para(run("secret words", "<w:vanish/>")))),
], ids=lambda value: value if isinstance(value, str) and "<" not in value else "")
def test_other_files_next_to_a_document_are_scanned(package, path, content):
    reports = scan_bytes(docx(para(run("Shown")), extra={path: content}), package)
    assert [r.name for r in reports] == [package, f"{package}!{path}"]
    assert not reports[0].suspicious and reports[0].visible == ["Shown"]
    assert [(f.level, f.text) for f in reports[1].findings] == [("high", "secret words")]


def test_other_files_that_cannot_be_scanned_are_listed():
    [_, picture] = scan_bytes(docx(para(run("Shown")), extra={"photo.png": PNG}), "mixed.zip")
    assert picture.name == "mixed.zip!photo.png" and picture.not_checked


def test_documents_inside_each_other_do_not_go_on_forever():
    data = docx(para(run("Shown")))
    for _ in range(6):
        data = docx(para(run("Shown")), extra={"next.docx": data})
    reports = scan_bytes(data, "a.docx")
    assert len(reports) == 5 and reports[-1].not_checked == "too many archives inside each other"


def test_the_usual_parts_of_a_document_are_not_reported_as_other_files():
    parts = {
        "_rels/.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        "docProps/app.xml": f'<Properties xmlns="{OFFICE}/extended-properties"/>',
        "docProps/thumbnail.jpeg": b"\xff\xd8\xff\xe0\0\x10JFIF\0",
        "docMetadata/LabelInfo.xml": '<labelList xmlns="http://schemas.microsoft.com/office/2020/mipLabelMetadata"/>',
        "customXml/item1.xml": '<b:Sources xmlns:b="urn:example"/>',
        "customXml/itemProps1.xml": f'<ds:datastoreItem xmlns:ds="{OFFICE}/customXml"/>',
        "_xmlsignatures/origin.sigs": "",
        "_xmlsignatures/sig1.xml": '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>',
        "word/settings.xml": f"<w:settings {NS}/>",
        "word/theme/theme1.xml": '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>',
        "word/people.xml": '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/>',
        "word/charts/chart1.xml": '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
        "word/embeddings/sheet1.xlsx": archive({"xl/workbook.xml": "<workbook/>"}),
        "word/fonts/font1.odttf": b"\x12\0\x34",
        "word/printerSettings/printerSettings1.bin": b"P\0r\0",
        "word/media/image1.png": PNG,
        "word/media/image2.svg": "<svg xmlns='http://www.w3.org/2000/svg'><!-- Generator: an editor --><path/></svg>",
    }
    [report] = scan_bytes(docx(para(run("Shown")), extra=parts), "file.docx")
    assert not report.not_checked
    assert sorted((f.level, f.kind) for f in report.findings) == [("info", "pictures"), ("medium", "embedded files")]


@pytest.mark.parametrize("data, folder", [(pptx(slide(box(words("Shown"))), extra={"notes.html": HTML, "ppt/media/image1.png": PNG}), "ppt/"),
                                          (xlsx(sheet(cell("A1", "Shown")), extra={"notes.html": HTML, "xl/media/image1.png": PNG}), "xl/")],
                         ids=["pptx", "xlsx"])
def test_other_files_next_to_other_documents_are_scanned(data, folder):
    [document, page] = scan_bytes(data, "mixed.zip")
    assert document.visible == ["Shown"] and not document.suspicious and not document.not_checked
    assert page.name == "mixed.zip!notes.html" and page.suspicious


def test_other_files_next_to_an_unsupported_document_are_scanned():
    reports = scan_bytes(archive({"xl/workbook.bin": b"\x83\x01\0", "notes.html": HTML}), "mixed.zip")
    assert [r.name for r in reports] == ["mixed.zip", "mixed.zip!notes.html"]
    assert reports[0].not_checked and reports[1].suspicious


def test_the_parts_of_an_unsupported_document_are_not_listed_one_by_one():
    vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape><br></v:shape></xml>'
    parts = {"[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
             "xl/workbook.bin": b"\x83\x01\0", "xl/drawings/vmlDrawing1.vml": vml,
             "xl/media/image1.png": PNG, "xl/printerSettings/printerSettings1.bin": b"P\0r\0",
             "docProps/app.xml": f'<Properties xmlns="{OFFICE}/extended-properties"/>'}
    [report] = scan_bytes(archive(parts), "book.xlsb")
    assert report.not_checked
