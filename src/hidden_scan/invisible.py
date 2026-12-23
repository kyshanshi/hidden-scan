"""Characters that draw nothing on screen but are still read by software."""
from __future__ import annotations

import re

# Tag characters and variation selectors can carry a whole message: each one maps to a letter or a byte.
_TAGS = "\U000e0000-\U000e007f"
_SELECTORS = "\U000e0100-\U000e01ef"
_SMUGGLED = re.compile(f"[{_TAGS}{_SELECTORS}]|[\ufe00-\ufe0f]{{2,}}")

_INVISIBLE = re.compile(
    "[\u034f\u061c\u115f\u1160\u17b4\u17b5\u180e\u200b-\u200f\u202a-\u202e\u2060-\u2064\u2066-\u206f"
    f"\u3164\ufeff\uffa0\ufff9-\ufffb{_TAGS}{_SELECTORS}]"
    "|[\ufe00-\ufe0f]{2,}"
)

_EMOJI = "\u2190-\u2bff\U0001f000-\U0001faff"
_FLAGS = "|".join("".join(chr(0xE0000 + ord(c)) for c in code) + "\U000e007f" for code in ("gbeng", "gbsct", "gbwls"))

# The same characters in places where they belong
_NORMAL = re.compile(
    f"(?<=[{_EMOJI}\ufe0f])\u200d(?=[{_EMOJI}])"                       # joined emoji
    f"|(?<=\U0001f3f4)(?:{_FLAGS})"                                    # flags of England, Scotland and Wales
    "|(?<=[\u0600-\u0dff\u1000-\u109f\ufb50-\ufdff\ufe70-\ufefc])[\u200c\u200d]"  # Arabic and Indic joining
    f"|(?<=[\u3400-\u9fff\U00020000-\U000323af])[{_SELECTORS}]"        # one variant selector after an ideograph
)
_RTL = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]")
_RTL_MARKS = re.compile("[\u200e\u200f\u061c]")


def _suspect(text: str) -> str:
    text = _NORMAL.sub("", text)
    return _RTL_MARKS.sub("", text) if _RTL.search(text) else text


def count(text: str) -> int:
    """How many invisible characters there are that ordinary text would not contain."""
    return sum(len(m.group()) for m in _INVISIBLE.finditer(_suspect(text)))


def count_smuggled(text: str) -> int:
    return sum(len(m.group()) for m in _SMUGGLED.finditer(_suspect(text)))


def strip(text: str) -> str:
    """Remove suspicious invisible characters, keep joined emoji and script joiners."""
    kept: list[str] = []
    rtl = bool(_RTL.search(text))
    pos = 0
    for m in _NORMAL.finditer(text):
        kept += [_INVISIBLE.sub("", text[pos:m.start()]), m.group()]
        pos = m.end()
    kept.append(_INVISIBLE.sub(lambda m: m.group() if rtl and _RTL_MARKS.fullmatch(m.group()) else "", text[pos:]))
    return "".join(kept)


def _decode(m: re.Match) -> str:
    run = m.group()
    if ord(run[0]) >= 0xE0000 and ord(run[0]) < 0xE0080:
        return '<tags: "' + "".join(chr(ord(c) - 0xE0000) if 0xE0020 <= ord(c) < 0xE007F else "" for c in run) + '">'
    data = bytes(ord(c) - 0xFE00 if ord(c) < 0xE0000 else ord(c) - 0xE0100 + 16 for c in run)
    return '<selectors: "' + data.decode("utf-8", "backslashreplace") + '">'


def reveal(text: str) -> str:
    """Make invisible characters readable, decoding the ones that spell out a message."""
    text = re.sub(f"[{_TAGS}]+|[\ufe00-\ufe0f{_SELECTORS}]{{2,}}", _decode, text)
    text = _INVISIBLE.sub(lambda m: "".join(f"<U+{ord(c):04X}>" for c in m.group()), text)
    return re.sub(r"[\x00-\x08\x0b-\x1f\x7f-\x9f]", lambda m: f"<U+{ord(m.group()):04X}>", text).replace("\n", " / ")
