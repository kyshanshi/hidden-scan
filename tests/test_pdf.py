import pytest
from makers import pdf

from hidden_scan import scan_bytes

pymupdf = pytest.importorskip("pymupdf")
SECRET = "secret words"
WHITE = (1, 1, 1)


def scan(draw, **metadata):
    [report] = scan_bytes(pdf(draw, **metadata), "file.pdf")
    assert not report.not_checked
    return report


def put(page, **kw):
    page.insert_text((72, 200), SECRET, **kw)


def test_an_ordinary_page_is_clean():
    r = scan(lambda p: put(p, fontsize=8, color=(0.4, 0.4, 0.4)))
    assert r.findings == []
    assert r.visible == [f"--- page 1 ---\nQuarterly report\n{SECRET}"]


@pytest.mark.parametrize("options, reason", [
    ({"color": WHITE}, "not visible on the drawn page"),
    ({"color": (0.97, 0.97, 0.97)}, "not visible on the drawn page"),
    ({"render_mode": 3}, "invisible rendering mode"),
    ({"fill_opacity": 0, "stroke_opacity": 0}, "transparent text"),
    ({"fontsize": 1}, "tiny text (1.0 pt)"),
])
def test_hidden_text(options, reason):
    r = scan(lambda p: put(p, **options))
    [f] = r.findings
    assert (f.level, f.kind, f.where, f.text) == ("high", reason, "page 1", SECRET)
    assert r.visible == ["--- page 1 ---\nQuarterly report"]


def test_text_outside_the_page():
    [f] = scan(lambda p: p.insert_text((-400, 200), SECRET)).findings
    assert (f.level, f.kind) == ("high", "outside the page")


def test_text_the_colour_of_its_background():
    def draw(page):
        page.draw_rect((50, 150, 400, 250), fill=(0.1, 0.2, 0.5), color=None)
        put(page, color=(0.1, 0.2, 0.5))
    assert [f.kind for f in scan(draw).findings] == ["not visible on the drawn page"]


def test_white_text_on_a_dark_background_is_fine():
    def draw(page):
        page.draw_rect((50, 150, 400, 250), fill=(0.1, 0.2, 0.5), color=None)
        put(page, color=WHITE)
    r = scan(draw)
    assert r.findings == [] and SECRET in r.visible[0]


def test_white_text_with_a_line_through_it():
    def draw(page):
        put(page, color=WHITE)
        page.draw_line((60, 196), (300, 196), color=(0, 0, 0))
    assert [f.kind for f in scan(draw).findings] == ["text colour matches the background"]


def test_covered_text():
    def draw(page):
        put(page)
        page.draw_rect((50, 150, 400, 250), fill=(0.9, 0.9, 0.9), color=None)
    assert [f.kind for f in scan(draw).findings] == ["not visible on the drawn page"]


@pytest.mark.parametrize("change", [lambda p: p.set_rotation(90), lambda p: p.set_cropbox((40, 40, 500, 500))])
def test_turned_and_cropped_pages(change):
    def draw(page):
        put(page, color=WHITE)
        change(page)
    r = scan(draw)
    assert [(f.kind, f.text) for f in r.findings] == [("not visible on the drawn page", SECRET)]
    assert "Quarterly report" in r.visible[0]


def test_a_scan_with_a_text_layer_is_only_medium():
    def draw(page):
        pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 40, 40), False)
        pix.clear_with(200)
        page.insert_image((50, 150, 400, 250), pixmap=pix)
        put(page, render_mode=3)
    [f] = scan(draw).findings
    assert f.level == "medium" and "scan" in f.note


def test_annotations_properties_and_embedded_files():
    def draw(page):
        page.add_text_annot((300, 300), SECRET)
        page.parent.embfile_add("data", b"x")
        page.parent.add_ocg("Layer", on=False)
    r = scan(draw, title="Report", keywords="word " * 40)
    assert sorted((f.level, f.kind) for f in r.findings) == [
        ("info", "document property"), ("medium", "annotation"), ("medium", "document property"),
        ("medium", "embedded file"), ("medium", "layer that is switched off")]


def test_hidden_annotations():
    def draw(page):
        page.add_text_annot((300, 300), SECRET).set_flags(pymupdf.PDF_ANNOT_IS_HIDDEN)
    assert [(f.level, f.kind) for f in scan(draw).findings] == [("high", "hidden annotation")]


def test_locked_and_damaged_files_are_not_called_clean():
    doc = pymupdf.open(stream=pdf(put))
    locked = doc.tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="x", owner_pw="y")
    assert scan_bytes(locked, "a.pdf")[0].not_checked == "password protected"
    assert scan_bytes(b"%PDF-1.7 nothing", "a.pdf")[0].not_checked
