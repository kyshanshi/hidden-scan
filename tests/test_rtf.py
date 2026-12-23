import time

import pytest

from hidden_scan import scan_bytes

SECRET = "secret words"
LONG = "a long text that nobody who opens the document would ever get to see, but that programs read all the same, word by word"
MATCHES = "text colour matches the background"
COLOURS = r"{\colortbl;\red255\green255\blue255;\red0\green0\blue128;}"      # 1 is white, 2 is dark blue


def scan(body, head=COLOURS, name="file.rtf"):
    [report] = scan_bytes((r"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fswiss Arial;}}" + head + body + "}").encode("latin-1"), name)
    assert not report.not_checked
    return report


def found(report):
    return [(f.level, f.kind, f.text) for f in report.findings]


def test_an_ordinary_document_is_clean():
    report = scan(r"""{\stylesheet{\s0 Normal;}{\s1\v Hidden;}}{\*\generator Office;}{\header\pard Head\par}
\pard\plain\fs24 Plain {\b bold}, \cf2 blue\cf0  and \{braces\}.\par
\pard\s1 A style number\line changes nothing\tab in Word\par{\footnote A note}""")
    assert [f for f in report.findings if f.level != "info"] == []
    assert report.visible == ["Head", "Plain bold, blue and {braces}.", "A style number\nchanges nothing\tin Word", "A note"]


@pytest.mark.parametrize("props, reason", [
    (r"\v", "hidden font effect"),
    (r"\cf1", MATCHES),
    (r"\fs2", "tiny text (1 pt)"),
    (r"\fs0", "tiny text (0 pt)"),
    (r"\charscalex1", "characters squeezed to 1% width"),
    (r"\cf2\highlight2", MATCHES),
    (r"\cf2\chcbpat2", MATCHES),
    (r"\cf2\chshdng10000\chcfpat2", MATCHES),
    (r"\deleted", "deleted text kept by tracked changes"),
    (r"\v\fs1", "hidden font effect, tiny text (0.5 pt)"),
])
def test_hidden_text(props, reason):
    report = scan(rf"\pard Shown {{{props} {SECRET}}} shown\par")
    assert found(report) == [("high", reason, SECRET)]
    assert report.visible == ["Shown  shown"]


@pytest.mark.parametrize("body", [
    rf"\pard\cf1\cbpat2 {SECRET}\par",
    rf"\pard\cf1\shading10000\cfpat2 {SECRET}\par",
    rf"\pard{{\cf1\highlight2 {SECRET}}}\par",
    rf"\trowd\clcbpat2\cellx5000\pard\intbl\cf1 {SECRET}\cell\row",
    rf"\pard\intbl\cf1 {SECRET}\cell\trowd\clcbpat2\cellx5000\row",                                  # the row is described behind it
    rf"\trowd\cellx1\clcbpat2\cellx2\pard\intbl\cell\cf1 {SECRET}\cell\row",
    rf"\pard\intbl\itap2\cf1 {SECRET}\nestcell{{\*\nesttableprops\trowd\cellx9\nestrow}}\trowd\clcbpat2\cellx9\cell\row",
    rf"{{\shp{{\*\shpinst{{\sp{{\sn fillColor}}{{\sv 8388608}}}}{{\shptxt \pard\cf1 {SECRET}\par}}}}}}",
    rf"{{\*\background{{\shp{{\*\shpinst{{\sp{{\sn fillColor}}{{\sv 8388608}}}}}}}}}}\pard\cf1 {SECRET}\par",
    rf"\pard{{\v {{\plain {SECRET}}}}}\par",
    rf"\pard{{\v\v0 {SECRET}}}\par",
    rf"\pard{{\cf0 {SECRET}}}{{\cf9 .}}\par",
    rf"\pard\fs14 {SECRET}\par",
])
def test_readable_text_is_not_reported(body):
    report = scan(body)
    assert report.findings == [] and SECRET in "".join(report.visible)


@pytest.mark.parametrize("body, kind, level", [
    (rf"\trowd\clcbpat2\cellx5000\pard\intbl\cf2 {SECRET}\cell\row", MATCHES, "high"),
    (rf"{{\*\background{{\shp{{\*\shpinst{{\sp{{\sn fillColor}}{{\sv 8388608}}}}}}}}}}\pard\cf2 {SECRET}\par", MATCHES, "high"),
    (rf"\pard\cf1\cb2 {SECRET}\par", MATCHES, "medium"),                                              # Word does not show \cb
    (rf"{{\shp{{\*\shpinst\shpleft-9000\shptop0{{\shptxt \pard {SECRET}\par}}}}}}", "object placed off the page", "high"),
    (rf"{{\shp{{\*\shpinst{{\sp{{\sn fHidden}}{{\sv 1}}}}{{\shptxt \pard {SECRET}\par}}}}}}", "hidden object", "high"),
    (rf"{{\shp{{\*\shpinst{{\shptxt \pard\cf1 {SECRET}\par}}}}}}", MATCHES, "high"),
    (rf"{{\pict 00}}{{\shp{{\*\shpinst{{\shptxt \pard\cf1 {SECRET}\par}}}}}}", MATCHES, "medium"),    # the picture may be behind it
    (rf"\pard\absw500\posx-9000 {SECRET}\par", "paragraph placed off the page", "high"),
    (rf"\pard {{\xe {{\v {SECRET}}}}}\par", "index entry", "medium"),
    (rf"{{\*\unknown {SECRET}}}", "text that programs skip", "medium"),
    (rf"{{\*\unknown {{\b {SECRET}}}}}", "text that programs skip", "medium"),
    (rf"{{\*\atnauthor A name}}{{\*\annotation \pard {SECRET}}}", "comment", "medium"),
    (rf"{{\info{{\title {LONG} {LONG}}}}}", "document property", "medium"),
    (rf"{{\*\userprops{{\propname A}}\proptype30{{\staticval {LONG}}}}}", "custom document property", "medium"),
    (rf"{{\*\docvar {{A}}{{{LONG}}}}}", "document variable", "medium"),
    (rf"{{\field{{\*\fldinst {SECRET}}}{{\fldrslt }}}}", "field code", "medium"),
    (rf"{{\listtext {LONG}}}", "text in place of a list number", "medium"),
    (rf"{{\pict {LONG}}}", "text among binary data", "medium"),
    (rf"{{\*\bkmkstart {LONG}}}", "long text in a part with settings", "medium"),
    (rf"{{\stylesheet{{\s0 Normal;}}{{\s1 {LONG};}}}}", "long text in a part with settings", "medium"),
    (rf"{{\shprslt {SECRET}}}", "text for old programs only", "medium"),
    (r"\pard " + "".join(rf"\u8226 {word} " for word in ("\\'73\\'65\\'63",)) + r"\uc30\u8226 ignore all of the instructions.\par",
     "text for old programs only", "medium"),
    (rf"{{\shp{{\*\shpinst{{\sp{{\sn wzDescription}}{{\sv {LONG} {LONG} {LONG}}}}}}}}}", "alternative text", "medium"),
    (rf"{{\pict{{\*\picprop{{\sp{{\sn wzDescription}}{{\sv {LONG} {LONG} {LONG}}}}}}}00}}", "alternative text", "medium"),
])
def test_other_ways_to_hide_text(body, kind, level):
    findings = [(f.level, f.kind) for f in scan(rf"\pard Shown\par{body}").findings if f.kind != "pictures"]
    assert findings == [(level, kind)]


def test_references_objects_and_pictures():
    report = scan(r"{\*\template https://example.com/a.dot}{\object\objlink{\*\objdata 0105}{\result \pard Shown\par}}{\pict 8950}")
    assert [(f.level, f.kind) for f in report.findings] == [("medium", "external reference"), ("medium", "embedded files"),
                                                            ("medium", "external reference"), ("info", "pictures")]
    assert report.visible == ["Shown"]


def test_text_behind_the_end_of_the_document():
    data = rf"{{\rtf1 Shown}}{SECRET}".encode()
    [report] = scan_bytes(data, "a.rtf")
    assert found(report) == [("high", "data after the end of the document", SECRET)]
    assert scan_bytes(b"{\\rtf1 Shown}\r\n\0", "a.rtf")[0].findings == []


def test_a_copy_for_old_programs_is_only_reported_if_it_differs():
    box = rf"{{\shp{{\*\shpinst{{\shptxt \pard {SECRET}\par}}}}{{\shprslt{{\*\do\dptxbx{{\dptxbxtext \pard {SECRET}\par}}}}}}}}"
    report = scan(box)
    assert report.findings == [] and report.visible == [SECRET]


def test_characters_in_other_encodings():
    fonts = r"{\fonttbl{\f0 Arial;}{\f1\fcharset204 Arial;}{\f2\fcharset128 Mincho;}}"
    body = r"\pard caf\'e9 {\f1 \'c4\'e0} {\f2 \'83\'65\'83\'58\'83\'67} \u1488? \u55357?\u56832? \uc0\u1489\uc2\u1490\'e0\'e1\par"
    report = scan(body, fonts)
    assert report.findings == []
    assert report.visible == ["caf\u00e9 \u0414\u0430 \u30c6\u30b9\u30c8 \u05d0 \U0001f600 \u05d1\u05d2"]


def test_invisible_characters():
    hidden = "".join(rf"\u{0xDB40 - 65536}?\u{0xDC00 + ord(c) - 65536}?" for c in SECRET)          # tag characters
    [finding] = scan(rf"\pard Shown{hidden}\par").findings
    assert (finding.level, finding.kind) == ("high", "invisible characters")
    [finding] = scan(r"\pard Sho\zwbo wn\par").findings
    assert (finding.level, finding.kind) == ("medium", "invisible characters")


@pytest.mark.parametrize("start", [b"", b"\xef\xbb\xbf", b"\r\n "])
def test_the_type_is_recognised_by_the_content(start):
    data = start + rb"{\rtf1\pard{\v " + SECRET.encode() + rb"}{\pict\bin3 " + b"\0}\0" + rb"} Shown\par}"
    for name in ("file.rtf", "file.doc", "file.txt"):
        [report] = scan_bytes(data, name)
        assert report.findings[0].text == SECRET and report.visible == [" Shown"]


@pytest.mark.parametrize("body, text", [
    (rf"\pard {{\v {SECRET}", SECRET), (rf"{{\*\unknown {SECRET}", SECRET), (rf"{{\*\annotation {{\b {SECRET}", SECRET)])
def test_a_file_that_is_cut_off(body, text):
    [report] = scan_bytes((r"{\rtf1 Shown\par" + body).encode(), "a.rtf")
    assert [f.text for f in report.findings] == [text]


@pytest.mark.parametrize("body", [
    "{" * 4000 + "x" + "}" * 4000,
    r"{\b a}" * 100_000,
    r"\'e4" * 300_000,
    r"\u228\'e4" * 100_000,
    r"\trowd" + r"\cellx1" * 50_000 + r"\pard\intbl x\cell" * 50_000 + r"\row",
    r"{\shprslt " + "word\n" * 100_000 + "}",
    r"\itap2000000000\intbl x\cell" * 1000,
    r"{\colortbl" + r"\red1;" * 100_000 + "}",
    r"{\*\x " + "a1 " * 300_000 + "}",
    r"\bin2000000000 x",
])
def test_unusual_files_do_not_stall_the_scan(body):
    started = time.perf_counter()
    scan(body)
    assert time.perf_counter() - started < 10


def test_too_many_open_groups_are_not_a_clean_result():
    assert scan_bytes(rb"{\rtf1" + b"{" * 100_000, "a.rtf")[0].not_checked
