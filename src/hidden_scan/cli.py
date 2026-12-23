"""The command line."""
from __future__ import annotations

import argparse
import json
import os
import sys

from . import invisible
from .report import Report
from .scan import scan_path

EPILOG = "Exit code: 0 nothing suspicious, 1 something suspicious found, 2 a document could not be checked or wrong usage."


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="hidden-scan", epilog=EPILOG,
                                 description="Find text in documents that people cannot see but AI models can read.")
    ap.add_argument("paths", nargs="+", metavar="PATH", help="files or folders; zip files and e-mails are searched too")
    ap.add_argument("--show", action="store_true",
                    help="also print the hidden text. For people: do not give this output to an AI model")
    ap.add_argument("--json", action="store_true", help="print the result as JSON")
    ap.add_argument("--visible-text", metavar="OUT", help="write only the text a reader can see to this file")
    args = ap.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")

    for path in args.paths:
        if not os.path.exists(path):
            print(f"hidden-scan: no such file or folder: {path}", file=sys.stderr)
            return 2
        if args.visible_text and os.path.exists(args.visible_text) and os.path.samefile(path, args.visible_text):
            print("hidden-scan: --visible-text would overwrite the file being scanned", file=sys.stderr)
            return 2
    reports = [r for path in args.paths for r in scan_path(path)]
    if args.visible_text:
        with open(args.visible_text, "w", encoding="utf-8") as f:
            for r in reports:
                f.write(f"===== {_name(r)} =====\n" + ("\n".join(r.visible) if not r.not_checked else "(not checked)") + "\n\n")

    if args.json:
        print(json.dumps([_as_dict(r, args.show) for r in reports], ensure_ascii=False, indent=2))
    else:
        _print(reports, args.show)
    if any(r.suspicious for r in reports):
        return 1
    return 2 if any(r.not_checked and not r.no_document for r in reports) else 0


def _name(report: Report) -> str:
    """File names can hold invisible characters and line breaks as well."""
    name = invisible.reveal(report.name)
    return name if len(name) <= 300 else name[:300] + "..."


def _as_dict(report: Report, show: bool) -> dict:
    return {"file": _name(report), "suspicious": report.suspicious, "not_checked": report.not_checked or None,
            "findings": [f.as_dict(show) for f in report.sorted()]}


def _print(reports: list[Report], show: bool) -> None:
    for r in reports:
        if r.findings or r.not_checked:
            print(_name(r))
            for f in r.sorted():
                print("    " + f.line(show))
            if r.not_checked:
                print(f"    [NOT CHECKED] {r.not_checked}")
            print()
    suspicious = sum(r.suspicious for r in reports)
    skipped = sum(bool(r.not_checked) for r in reports)
    print(f"{len(reports)} file{'s' if len(reports) != 1 else ''}: {suspicious} suspicious, {skipped} not checked.")
