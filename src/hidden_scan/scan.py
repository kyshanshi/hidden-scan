"""Works out what kind of file something is and hands it to the right checker."""
from __future__ import annotations

import io
import os
import re
import zipfile
from pathlib import Path

from . import docx, mail, markup, odf, pdf, pptx, rtf, xlsx
from .report import Report

MAX_FILE = 200 * 1024 * 1024
MAX_ARCHIVE = 1024 * 1024 * 1024
MAX_DEPTH = 3
WORD = {".docx", ".docm", ".dotx", ".dotm"}
POWERPOINT = {".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm"}
OPENDOCUMENT = {".odt", ".ott", ".odm", ".odp", ".otp", ".odg", ".otg", ".ods", ".ots"}
EXCEL = {".xlsx", ".xlsm", ".xltx", ".xltm", ".xlam"}
FLAT_ODF = re.compile(rb"<\w{0,20}:?document\b[^>]{0,5000}urn:oasis:names:tc:opendocument:xmlns:office:1\.0")
MARKUP = {".html": "html", ".htm": "html", ".xhtml": "html", ".md": "markdown", ".markdown": "markdown",
          ".xml": "xml", ".svg": "xml"}


def scan_path(path: str | os.PathLike) -> list[Report]:
    """Scan a file, or everything in a folder. Zip files give one report for each file inside."""
    path = Path(path)
    if not path.is_dir():
        return _scan_file(path)
    reports = []
    for folder, folders, files in os.walk(path):
        folders[:] = sorted(f for f in folders if f != ".git")
        for name in sorted(files):
            reports += _scan_file(Path(folder) / name)
    return reports


def _scan_file(path: Path) -> list[Report]:
    try:
        if path.stat().st_size > MAX_FILE:
            return [Report(str(path), not_checked="larger than 200 MB")]
        return scan_bytes(path.read_bytes(), str(path))
    except OSError as e:
        return [Report(str(path), not_checked=f"cannot be read ({type(e).__name__})")]


def scan_bytes(data: bytes, name: str, _depth: int = 0) -> list[Report]:
    """Scan a file that is already in memory. The name is used in the report and to recognise the type."""
    report = Report(name)
    ext = os.path.splitext(name)[1].lower()
    try:
        # The content decides, so that renaming a file does not get it past the scan
        if data.startswith(b"PK\x03\x04") or ext in WORD | POWERPOINT | EXCEL | OPENDOCUMENT | {".zip"}:
            z = zipfile.ZipFile(io.BytesIO(data))
            names = z.namelist()
            folder = "word/" if ext in WORD else "ppt/" if ext in POWERPOINT else "xl/" if ext in EXCEL else next(
                (f for f in ("word/", "ppt/", "xl/") if any(n.startswith(f) for n in names)), "")
            if folder == "word/":
                docx.scan(data, report)
                if not report.not_checked:
                    return [report, *_scan_members(z, docx.other_files(z), name, _depth)]
            elif folder:
                (pptx if folder == "ppt/" else xlsx).scan(data, report)
                return [report, *_scan_members(z, docx.other_files(z, folder), name, _depth)]
            elif ext in OPENDOCUMENT or "mimetype" in names and b"opendocument" in z.read("mimetype"):
                odf.scan(data, report)
                return [report, *_scan_members(z, odf.other_files(z), name, _depth)]
            else:
                return _scan_zip(z, name, _depth)
        elif data.startswith(b"%PDF-") or ext == ".pdf":
            pdf.scan(data, report)
        elif m := re.match(rb"(\xef\xbb\xbf)?\s*(?=\{\\rt)", data):
            rtf.scan(data[m.end():], report)
        elif data.startswith((b"\xd0\xcf\x11\xe0", b"\x78\x9f\x3e\x22")):       # .doc, .xls, .ppt and .msg; winmail.dat
            report.not_checked = "this type is not supported"
        elif mail.is_mail(data, ext):
            return mail.scan(data, name, lambda inner, inner_name: _scan_inner(inner, inner_name, _depth))
        elif (text := _decode(data)) is None:
            report.not_checked, report.no_document = "this type is not supported", True
        else:
            kind = MARKUP.get(ext, "text")
            if kind == "text" and re.match(r"\s*(<!doctype html|<html\b)", text[:2000], re.I):
                kind = "html"
            if b"<" in data[:200] and FLAT_ODF.search(data[:5000]):
                odf.scan_flat(odf.parse(data), report)
            else:
                markup.scan(text, kind, report)
    except Exception as e:       # one damaged file must not stop the scan or pass as clean
        report.not_checked = f"damaged or unusual file ({type(e).__name__})"
    return [report]


def _scan_inner(data: bytes, name: str, depth: int) -> list[Report]:
    if depth >= MAX_DEPTH:
        return [Report(name, not_checked="too many archives inside each other")]
    return scan_bytes(data, name, depth + 1)


def _decode(data: bytes) -> str | None:
    """The text of a file, or None if it is binary."""
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = data.decode("utf-16", "replace")
    elif b"\0" in data[:8192]:
        return None
    else:
        text = data.decode("utf-8-sig", "replace")
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _scan_zip(z: zipfile.ZipFile, name: str, depth: int) -> list[Report]:
    if sum(i.file_size for i in z.infolist()) > MAX_ARCHIVE:
        return [Report(name, not_checked="unpacks to more than 1 GB")]
    return _scan_members(z, [i for i in z.infolist() if not i.is_dir()], name, depth) or [Report(name)]


def _scan_members(z: zipfile.ZipFile, members: list[zipfile.ZipInfo], name: str, depth: int) -> list[Report]:
    if members and depth >= MAX_DEPTH:
        return [Report(name, not_checked="too many archives inside each other")]
    reports = []
    for info in members:
        inner = f"{name}!{info.filename}"
        if info.flag_bits & 1:
            reports.append(Report(inner, not_checked="password protected"))
        elif info.file_size > MAX_FILE:
            reports.append(Report(inner, not_checked="larger than 200 MB"))
        else:
            reports += scan_bytes(z.read(info), inner, depth + 1)
    return reports
