"""What a scan found.

A report may be handed to an AI model, so by default it must not carry anything the author of the
scanned file wrote. `where` and `note` are always the scanner's own words. Everything taken from the
file (hidden text, names of comment authors, shapes, layers...) goes into `text` or `label`, which are
only shown when the caller asks for them.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from . import invisible

LEVELS = ("high", "medium", "info")


@dataclass
class Finding:
    level: str
    kind: str
    where: str
    text: str = ""
    note: str = ""
    label: str = ""

    def line(self, show: bool = False) -> str:
        parts = [f"[{self.level.upper()}] {self.kind}", self.where]
        if self.text:
            count = f"{len(self.text)} character" + ("s" if len(self.text) != 1 else "")
            zero_width = invisible.count(self.text)
            parts.append(count + (f" ({zero_width} invisible)" if zero_width else ""))
        if self.note:
            parts.append(self.note)
        out = " | ".join(parts)
        if show and self.label:
            out += f"\n        name: {invisible.reveal(self.label[:200])}"
        if show and self.text:
            shown = invisible.reveal(self.text[:800])
            out += f"\n        text: {shown}" + (" ... (cut)" if len(self.text) > 800 else "")
        return out

    def as_dict(self, show: bool = False) -> dict:
        d = {"level": self.level, "kind": self.kind, "where": self.where, "characters": len(self.text)}
        if self.note:
            d["note"] = self.note
        if show:
            d["text"] = invisible.reveal(self.text)
            if self.label:
                d["name"] = invisible.reveal(self.label)
        return d


@dataclass
class Report:
    name: str
    findings: list[Finding] = field(default_factory=list)
    visible: list[str] = field(default_factory=list)
    not_checked: str = ""     # why the file could not be checked; empty if it was
    no_document: bool = False  # not checked because it is a picture, a program or the like, not a document

    def add(self, level: str, kind: str, where: str, text: str = "", note: str = "", label: str = "") -> None:
        self.findings.append(Finding(level, kind, where, text, note, label))

    def add_invisible(self, text: str, where: str) -> None:
        """Report zero-width and other invisible characters in otherwise visible text."""
        n = invisible.count(text)
        if not n:
            return
        smuggled = invisible.count_smuggled(text)
        note = f"{n} invisible character" + ("s" if n != 1 else "")
        if smuggled:
            note += f", {smuggled} of them can spell out a hidden message"
        self.add("high" if smuggled or n >= 5 else "medium", "invisible characters", where, text, note)

    def add_pieces(self, pieces: list[tuple[str, str, str]], where: str) -> None:
        """Report a paragraph given as pieces of text, why each cannot be seen ('' if it can), and a note if that is not certain."""
        groups: list[list] = []
        current: list | None = None
        for text, reason, note in pieces:
            if not reason:
                current = None
            elif current is not None and current[:2] == [reason, note]:
                current[2] += text
            else:
                current = [reason, note, text]
                groups.append(current)
        for reason, note, text in groups:
            if text.strip() or invisible.count(text):
                self.add("medium" if note else "high", reason, where, text, note)
        shown = "".join(text for text, reason, note in pieces if not reason or note)
        self.add_invisible(shown, where)
        if (clean := invisible.strip(shown)).strip():
            self.visible.append(clean)

    @property
    def suspicious(self) -> bool:
        return any(f.level in ("high", "medium") for f in self.findings)

    def sorted(self) -> list[Finding]:
        return sorted(self.findings, key=lambda f: LEVELS.index(f.level))
