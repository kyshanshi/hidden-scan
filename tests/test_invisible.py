import pytest

from hidden_scan import invisible, scan_bytes


def tags(text):
    return "".join(chr(0xE0000 + ord(c)) for c in text)


def selectors(data):
    return "".join(chr(0xFE00 + b) if b < 16 else chr(0xE0100 + b - 16) for b in data)


@pytest.mark.parametrize("text", [
    "plain", "\U0001f468\u200d\U0001f469\u200d\U0001f467", "\u2764\ufe0f\u200d\U0001f525", "\U0001f3f4" + tags("gbsct") + "\U000e007f",
    "\u0645\u06cc\u200c\u062e\u0648\u0627\u0647\u0645", "\u0915\u094d\u200d\u0937", "\u05e9\u05dc\u05d5\u05dd\u200f (x)",
])
def test_normal_uses(text):
    assert invisible.count(text) == 0 and invisible.strip(text) == text


def test_messages_are_found_and_decoded():
    for hidden, shown in ((tags("Hi there"), '<tags: "Hi there">'), (selectors(b"Hi there"), '<selectors: "Hi there">')):
        [report] = scan_bytes(("ok\u263a" + hidden).encode(), "a.txt")
        [f] = report.findings
        assert f.level == "high" and "8 of them can spell out a hidden message" in f.note
        assert invisible.reveal(f.text) == "ok\u263a" + shown
        assert report.visible == ["ok\u263a"]


def test_a_message_behind_a_flag_is_still_found():
    assert invisible.count("\U0001f3f4" + tags("gbsct") + "\U000e007f" + tags("abc")) == 3


def test_levels():
    level = lambda n: scan_bytes(("a" + "\u200b" * n).encode(), "a.txt")[0].findings[0].level
    assert level(1) == "medium" and level(5) == "high"


def test_byte_order_marks_and_utf16():
    assert scan_bytes("\ufeffhello".encode(), "a.txt")[0].findings == []
    assert scan_bytes("he\u200bllo".encode("utf-16"), "a.txt")[0].suspicious


def test_reveal_leaves_no_control_characters():
    assert invisible.reveal("a\x1b[31mb\nc\u202e") == "a<U+001B>[31mb / c<U+202E>"
