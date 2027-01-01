"""E-mail (.eml, .emlx, .mbox) and web pages saved as one file (.mht, .mhtml).

A message can hold the same text twice, as a web page and as plain text. Mail programs show the page, while many
programs that process mail read the plain text, so it matters whether both say the same.
"""
from __future__ import annotations

import base64
import binascii
import codecs
import email
import os
import re
from collections.abc import Callable
from email.message import Message

from . import invisible, markup
from .report import Report

EXTENSIONS = {".eml", ".emlx", ".mbox", ".mht", ".mhtml"}
SHOWN = ("from", "to", "cc", "date", "subject")
ONLY_ONCE = ("from", "subject", "date", "content-type", "content-transfer-encoding", "content-disposition")
# Headers that mail servers fill, often with a few words. Those of spam filters contain whole sentences.
TECHNICAL = re.compile(r"received.*|authentication-results|arc-.*|dkim-.*|domainkey-.*|.*-signature|list-.*|x-ms-.*|x-google-.*|x-microsoft.*"
                       r"|x-forefront.*|x-exchange.*|thread-.*|in-reply-to|references|message-id|return-path|content-type|content-disposition"
                       r"|reply-to|sender|bcc|delivered-to|x-mailer|user-agent|disposition-notification-to|autocrypt|precedence|feedback-id"
                       r"|diagnostic-code|.*-recipient|.*-mta|x-converted-to-plain-text")
SPAM_FILTER = re.compile(r"x-.*(spam|virus|scan|antiabuse|report).*")
STANDARD_PREAMBLE = re.compile(r"\W*((end of )?(mime|multi-?part) message|this is an? (multi-?part|cryptographically signed|(s/)?mime|openpgp)"
                               r"[^.:;,]{0,20} message( in mime format| with multiple parts)?)\W*", re.I)
ENCODED_WORD = re.compile(r"=\?([^?\s]{1,60})\?([bq])\?([^?\n]{0,2000})\?=(\s+(?==\?))?", re.I)
HEADER_LINE = re.compile(rb"([!-9;-~]{1,80}):[^\n]*\n?|[ \t][^\n]*\n?")
MBOX_START = re.compile(rb"(?:\A|\n\r?\n)From [^\r\n]{5,300}\r?\n(?=[!-9;-~]{1,80}:)")
WORD = re.compile(r"[\u3040-\u30ff\u3400-\u9fff]|[^\W_\u3040-\u30ff\u3400-\u9fff]+")
ADDRESS = re.compile(r"(?:https?://|www\.|mailto:)[^\s<>]+|[\w.+-]{1,64}@[\w.-]{1,255}", re.I)
MAX_MESSAGES = 4            # messages inside each other

Inner = Callable[[bytes, str], "list[Report]"]


def is_mail(data: bytes, ext: str) -> bool:
    """Whether a file that has no other type is a message."""
    if ext in EXTENSIONS or MBOX_START.match(data):
        return True
    place, names = 0, set()
    while len(names) < 50 and place < 50_000 and (m := HEADER_LINE.match(data, place)):
        place = m.end()
        if m[1]:
            names.add(m[1].lower())
    return b"mime-version" in names and b"content-type" in names or b"received" in names and b"from" in names or (
        b"from" in names and bool(names & {b"date", b"message-id"}) and bool(names & {b"to", b"subject"}))


def scan(data: bytes, name: str, inner: Inner) -> list[Report]:
    """One report for the message and one for each text and file in it."""
    ext = os.path.splitext(name)[1].lower()
    if ext == ".emlx" and (m := re.match(rb"\s{0,9}(\d{1,12})\s{0,9}\n", data)):      # begins with the length of the message
        data = data[m.end():m.end() + int(m[1])]
    starts = [m for m in MBOX_START.finditer(data)] if ext == ".mbox" or data.startswith(b"From ") else []
    if len(starts) > 1:
        ends = [m.start() for m in starts[1:]] + [len(data)]
        reports = []
        for number, (start, end) in enumerate(zip(starts, ends), 1):
            reports += _Mail(f"{name}!message {number}", inner).read(email.message_from_bytes(data[start.end():end]))
        return reports
    return _Mail(name, inner).read(email.message_from_bytes(data))


class _Mail:
    def __init__(self, name: str, inner: Inner, depth: int = 0):
        self.name, self.inner, self.depth = name, inner, depth
        self.report = Report(name)
        self.others: list[Report] = []
        self.bodies = self.files = self.messages = self.pictures = 0

    def read(self, message: Message) -> list[Report]:
        self.headers(message, True)
        self.part(message)
        if self.pictures:
            self.report.add("info", "pictures", f"{self.pictures} in the message", note="text inside pictures is not checked")
        return [self.report, *self.others]

    # ---------------------------------------------------------------- Headers

    def headers(self, message: Message, top: bool) -> None:
        report, seen, shown = self.report, {}, []
        for key, raw in message.raw_items():
            name, text = key.lower(), decode_header(str(raw))
            seen[name] = seen.get(name, 0) + 1
            if top and name in SHOWN:
                report.add_invisible(text, f"header, {name}")
                if seen[name] == 1:
                    shown.append(f"{name.capitalize()}: {invisible.strip(text)}")
            if name in ONLY_ONCE and seen[name] == 2:
                report.add("medium", "header that occurs twice", "header", text, "programs differ in which one they use", key)
            if name in SHOWN:
                continue
            words = sum(bool(re.fullmatch(r"[^\W\d_]{2,}|[\u3040-\u9fff]", word)) for word in WORD.findall(ADDRESS.sub(" ", text)))
            if words >= (40 if TECHNICAL.fullmatch(name) else 6):
                report.add("info" if SPAM_FILTER.fullmatch(name) else "medium", "text in a header", "header that mail programs do not show",
                           text, "", key)
            elif invisible.count(text):
                report.add_invisible(text, "header that mail programs do not show")
        report.visible += shown

    # ---------------------------------------------------------------- Parts

    def part(self, part: Message, shown: str | None = None) -> str | None:
        """Checks a part and returns the text it shows. If `shown` is given, that is displayed in place of this part."""
        kind = part.get_content_type()
        payload = part.get_payload()
        if kind == "multipart/encrypted" or kind in ("application/pkcs7-mime", "application/x-pkcs7-mime"):
            self.others.append(Report(self.next_file(part), not_checked="encrypted, or signed in a way that hides the content"))
        elif kind == "message/rfc822" or kind == "message/global":
            self.message(part)
        elif kind == "message/external-body":
            self.report.add("medium", "external reference", "content of the message", note="may load content from elsewhere when opened")
        elif isinstance(payload, list):
            return self.parts(part, payload, kind, shown)
        elif kind.startswith("multipart/"):
            if (payload or "").strip():
                self.report.add("medium", "damaged structure", "the message", _raw(payload), "programs differ in what they show")
        elif self.is_body(part, kind):
            return self.body(part, kind, shown)
        else:
            self.file(part, kind)
        return None

    def parts(self, part: Message, parts: list[Message], kind: str, shown: str | None) -> str | None:
        for text, where in ((part.preamble, "before the first part"), (part.epilogue, "behind the last part")):
            text = _raw(text or "").strip()
            if re.search(r"\w{2}", text) and not STANDARD_PREAMBLE.fullmatch(text[:300]):
                self.report.add("medium", "text outside of the parts of the message", where, text, "mail programs do not show it")
        for inner in parts:
            self.headers(inner, False)
        if kind != "multipart/alternative":
            texts = [self.part(inner, shown) for inner in parts]
            return "\n".join(text for text in texts if text is not None) if any(text is not None for text in texts) else None
        # Mail programs show the last version they know, which is the web page if there is one
        pages = [inner for inner in parts if _contains(inner, "text/html")] or [inner for inner in parts if _contains(inner, "text/plain")]
        text = self.part(pages[-1], shown) if pages else None
        for inner in parts:
            if not pages or inner is not pages[-1]:
                self.part(inner, text if shown is None else shown)
        return text

    @staticmethod
    def is_body(part: Message, kind: str) -> bool:
        ext = os.path.splitext(part.get_filename() or "")[1].lower()
        return kind.startswith("text/") and part.get_content_disposition() != "attachment" and ext in ("", ".txt", ".htm", ".html")

    def body(self, part: Message, kind: str, shown: str | None) -> str:
        self.bodies += 1
        is_page = kind in ("text/html", "text/x-amp-html")
        report = Report(f"{self.name}!body {self.bodies} ({'web page' if is_page else 'text'})")
        self.others.append(report)
        data = self.content(part, report)
        try:
            charset = codecs.lookup(part.get_content_charset() or "utf-8").name
            text = data.decode(charset, "replace")
        except (LookupError, UnicodeError, ValueError):
            text = data.decode("utf-8", "replace")
        if "\ufffd" in text and part.get_content_charset() is None:
            text = data.decode("cp1252", "replace")
        text = text.removeprefix("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
        markup.scan(text, "html" if is_page else "text", report)
        visible = "\n".join(report.visible)
        if shown is not None:
            report.visible = []
            if kind != "text/calendar" and (extra := differences(visible, shown)):
                report.add("medium", "text that differs from the version shown", "another version of the message", extra,
                           "mail programs show the web page, other programs often read this")
        return visible

    def content(self, part: Message, report: Report) -> bytes:
        """The decoded content. Text between encoded data is dropped by mail programs."""
        raw = str(part.get("Content-Transfer-Encoding", ""))
        encoding = raw.strip()
        if encoding != raw:  # Python 3.10 keeps whitespace when choosing the decoder in get_payload().
            part.replace_header("Content-Transfer-Encoding", encoding)
        if encoding.lower() == "base64" and isinstance(payload := part.get_payload(), str):
            lines = [line for line in payload.splitlines() if len(line.split()) > 2]
            if lines:
                report.add("medium", "text among binary data", "encoded part", _raw("\n".join(lines)), "mail programs do not show it")
        return part.get_payload(decode=True) or b""

    def next_file(self, part: Message) -> str:
        self.files += 1
        return f"{self.name}!{decode_header(part.get_filename() or '').strip() or f'attachment {self.files}'}"

    def file(self, part: Message, kind: str) -> None:
        name = self.next_file(part)
        reports = self.inner(self.content(part, self.report), name)
        if reports[0].no_document and kind.startswith("image/"):
            self.pictures += 1
        elif not (reports[0].no_document and kind.endswith("-signature")):
            self.others += reports

    def message(self, part: Message) -> None:
        self.messages += 1
        name, payload = f"{self.name}!message {self.messages}", part.get_payload()
        inner = payload[0] if isinstance(payload, list) and payload else None
        if self.depth >= MAX_MESSAGES:
            self.others.append(Report(name, not_checked="too many messages inside each other"))
        elif inner is None:
            self.others.append(Report(name, not_checked="damaged message"))
        else:
            if not inner.keys() and isinstance(text := inner.get_payload(), str) and re.fullmatch(r"[\w+/=\s]+", text):    # encoded as a whole
                try:
                    inner = email.message_from_bytes(base64.b64decode(text))
                except binascii.Error:
                    pass
            self.others += _Mail(name, self.inner, self.depth + 1).read(inner)


def _contains(part: Message, kind: str) -> bool:
    return any(p.get_content_type() == kind for p in part.walk())


def _raw(text: str) -> str:
    """Text as the parser keeps it, with bytes above 127 in a form of their own."""
    return text.encode("utf-8", "surrogateescape").decode("utf-8", "replace")


def decode_header(value: str) -> str:
    """A header as mail programs show it, with "=?utf-8?q?...?=" turned into text."""
    out, place = [], 0
    pending, charset = b"", ""            # a character may be spread over two encoded words
    value = re.sub(r"\r?\n(?=[ \t])", "", _raw(value))

    def flush() -> None:
        nonlocal pending
        if pending:
            try:
                out.append(pending.decode(charset, "replace"))
            except (LookupError, UnicodeError, ValueError):
                out.append(pending.decode("utf-8", "replace"))
            pending = b""

    for m in ENCODED_WORD.finditer(value):
        if m.start() != place:
            flush()
            out.append(value[place:m.start()])
        place, name = m.end(), m[1].partition("*")[0].lower()
        if name != charset:
            flush()
            charset = name
        if m[2] in "bB":
            try:
                pending += base64.b64decode(m[3] + "=" * (-len(m[3]) % 4))
            except binascii.Error:
                pending += m[3].encode()
        else:
            pending += binascii.a2b_qp(m[3].encode(), header=True)
    flush()
    return "".join([*out, value[place:]])


def differences(text: str, shown: str) -> str:
    """The passages of a text that the version on the screen does not contain. Small differences are normal."""
    def words(source: str) -> list[re.Match]:
        return list(WORD.finditer(ADDRESS.sub(lambda m: " " * len(m[0]), source)))

    other = [m[0].casefold() for m in words(shown)]
    known = set(zip(other, other[1:], other[2:]))
    here = words(text)
    plain = [m[0].casefold() for m in here]
    covered = [False] * len(plain)
    for i, three in enumerate(zip(plain, plain[1:], plain[2:])):
        if three in known:
            covered[i] = covered[i + 1] = covered[i + 2] = True
    passages, start = [], None
    for i, is_covered in enumerate([*covered, True]):
        if not is_covered and start is None:
            start = i
        elif is_covered and start is not None:
            if i - start >= 5:
                passages.append(text[here[start].start():here[i - 1].end()])
            start = None
    return "\n".join(passages)
