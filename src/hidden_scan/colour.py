"""Colours, as far as deciding whether text blends into its background needs them."""
from __future__ import annotations

import re

RGB = tuple[int, int, int]
WHITE: RGB = (255, 255, 255)
_NAMES = {"white": WHITE, "snow": (255, 250, 250), "ivory": (255, 255, 240), "whitesmoke": (245, 245, 245),
          "ghostwhite": (248, 248, 255), "floralwhite": (255, 250, 240), "black": (0, 0, 0), "red": (255, 0, 0),
          "green": (0, 128, 0), "blue": (0, 0, 255), "yellow": (255, 255, 0), "gray": (128, 128, 128),
          "grey": (128, 128, 128), "navy": (0, 0, 128), "orange": (255, 165, 0)}


def from_hex(value: str | None) -> RGB | None:
    value = (value or "").strip().lstrip("#")
    if re.fullmatch(r"[0-9a-fA-F]{3}", value):
        value = "".join(c * 2 for c in value)
    if not re.fullmatch(r"[0-9a-fA-F]{6}", value):
        return None
    return int(value[:2], 16), int(value[2:4], 16), int(value[4:], 16)


def from_css(value: str) -> RGB | None:
    """The colour in a CSS value, or None if there is none we understand."""
    value = value.strip()[:200].lower()
    if m := re.search(r"#[0-9a-f]{3,8}\b", value):
        digits = m.group()[1:]
        return from_hex(digits[:3] if len(digits) in (3, 4) else digits[:6])
    if m := re.search(r"rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)", value):
        return tuple(min(255, int(g)) for g in m.groups())  # type: ignore[return-value]
    return next((_NAMES[w] for w in re.findall(r"[a-z]+", value) if w in _NAMES), None)


def near(a: RGB | None, b: RGB | None, tolerance: int = 24) -> bool:
    return a is not None and b is not None and all(abs(x - y) <= tolerance for x, y in zip(a, b))
