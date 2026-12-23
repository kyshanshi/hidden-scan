"""Compares the shapes of letters on a PDF page with the letters that are stored for them.

A font can draw one letter and tell programs that it is another. No reading is attempted here: a font is
only suspicious if most of its letters look nothing like what they are supposed to be.
"""
from __future__ import annotations

SIZE = 16                     # letters are compared as SIZE x SIZE black and white pictures
HEIGHT = 48                   # pixels a line of text is drawn with
MIN_LETTERS = 8               # different letters a font has to show
MAX_LOOKS = 5000              # letters looked at in one file, about ten seconds
BEST = 6                      # a letter fits if it is among this many most similar ones
MIN_FIT = 0.42                # share of letters that have to fit. Of 414 fonts, all but six ornate or symbol fonts reach 0.47;
                              # with their letters mixed up, none gets past 0.45
LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
CODES = frozenset(map(ord, LETTERS))
SAME = {"0": "o", "1": "l", "i": "l", "j": "l", "|": "l", "5": "s", "2": "z", "8": "b"}      # hard to tell apart
MODELS = ("helv", "hebo", "heit", "tiro", "tibo", "tiit", "cour", "cobo")

Shape = tuple[int, float]     # the picture as the bits of a number, and how wide it is for its height
_models: list[tuple[str, Shape]] = []


def kind(letter: str) -> str:
    letter = letter.lower()
    return SAME.get(letter, letter)


def shape(samples: bytes, width: int, height: int, stride: int) -> Shape | None:
    """The outline of whatever is darker or lighter than the background."""
    rows = [samples[y * stride:y * stride + width] for y in range(height)]
    counts = [0] * 256
    for row in rows:
        for v in set(row):
            counts[v] += row.count(v)
    background = counts.index(max(counts))
    away = max((abs(v - background) for v, n in enumerate(counts) if n), default=0)
    # Letters on a photo or a pattern cannot be told from what is behind them
    plain = sum(n for v, n in enumerate(counts) if abs(v - background) <= 25 or away - abs(v - background) <= 60)
    if away < 60 or plain < 0.7 * width * height:
        return None
    limit = away // 2
    ink = [[abs(v - background) > limit for v in row] for row in rows]
    lines = [y for y, row in enumerate(ink) if any(row)]
    columns = [x for x in range(width) if any(row[x] for row in ink)]
    if not lines or not columns:
        return None
    top, left = lines[0], columns[0]
    h, w = lines[-1] - top + 1, columns[-1] - left + 1
    bits = 0
    for j in range(SIZE):
        row = ink[top + (2 * j + 1) * h // (2 * SIZE)]
        for i in range(SIZE):
            bits = bits << 1 | row[left + (2 * i + 1) * w // (2 * SIZE)]
    return bits, w / h


def likeness(a: Shape, b: Shape) -> float:
    together = (a[0] | b[0]).bit_count()
    if not together:
        return 0
    ratio = max(a[1], b[1]) / max(min(a[1], b[1]), 0.01)
    return (a[0] & b[0]).bit_count() / together / (1 + max(0, ratio - 1.3))


def models(pymupdf) -> list[tuple[str, Shape]]:
    """What letters look like in common fonts."""
    if not _models:
        found = []
        for name in MODELS:
            doc = pymupdf.open()
            page = doc.new_page(width=60 * len(LETTERS), height=80)
            font, writer = pymupdf.Font(name), pymupdf.TextWriter(page.rect)
            for n, letter in enumerate(LETTERS):
                writer.append((60 * n + 8, 58), letter, font=font, fontsize=44)
            writer.write_text(page)
            pix = page.get_pixmap(colorspace=pymupdf.csGRAY, alpha=False)
            samples = bytes(pix.samples)
            for n, letter in enumerate(LETTERS):
                if s := shape(samples[60 * n:], 60, pix.height, pix.stride):
                    found.append((kind(letter), s))
        _models.extend(found)
    return _models


def fits(letter: str, seen: Shape, known: list[tuple[str, Shape]]) -> bool:
    best: dict[str, float] = {}
    for k, s in known:
        best[k] = max(best.get(k, 0), likeness(seen, s))
    return kind(letter) in sorted(best, key=best.__getitem__, reverse=True)[:BEST]


class Letters:
    """The letters of each font that have been looked at, and whether they fit what is stored for them."""

    def __init__(self) -> None:
        self.found: dict[str, dict[tuple[int, int], bool]] = {}
        self.looks: dict[tuple[str, int, int], int] = {}
        self.left = MAX_LOOKS

    def look_at(self, page, spans: list[dict], pymupdf) -> None:
        drawn = None
        for span in spans:
            if span.get("dir", (1, 0))[0] < 0.99 or span.get("size", 0) < 4:      # not turned, not too small
                continue
            found = self.found.setdefault(span["font"], {})
            for code, glyph, _, box in span["chars"]:
                if code not in CODES or found.get((code, glyph)) or self.left <= 0:
                    continue
                key = (span["font"], code, glyph)
                rect = pymupdf.Rect(box)
                if self.looks.get(key, 0) >= 3 or rect.is_empty:      # something may be in the way the first time
                    continue
                self.looks[key] = self.looks.get(key, 0) + 1
                self.left -= 1
                drawn = drawn or page.get_displaylist()
                zoom = HEIGHT / rect.height
                pix = drawn.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), colorspace=pymupdf.csGRAY, alpha=False, clip=rect)
                if pix.width > 1 and pix.height > 1 and (seen := shape(bytes(pix.samples), pix.width, pix.height, pix.stride)):
                    found[code, glyph] = fits(chr(code), seen, models(pymupdf))

    def wrong(self, font: str) -> bool:
        """Whether most letters of a font look like others than the ones that are stored."""
        found = self.found.get(font, {}).values()
        return len(found) >= MIN_LETTERS and sum(found) / len(found) < MIN_FIT
