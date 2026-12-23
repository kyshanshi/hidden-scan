# hidden-scan

[![Tests](https://github.com/kyshanshi/hidden-scan/actions/workflows/tests.yml/badge.svg)](https://github.com/kyshanshi/hidden-scan/actions/workflows/tests.yml)

Finds text in documents that people cannot see but AI models can read.

A document can look harmless and still carry instructions for the AI model that is asked to summarise it: white text on a white page, a hidden paragraph, an HTML comment, characters that take up no space. This is known as indirect prompt injection. hidden-scan is a small program that checks a file **before** a model gets to see it. It uses no AI itself and sends nothing anywhere.

```
$ hidden-scan application.docx
application.docx
    [HIGH] text colour matches the background | body, paragraph 14 | 212 characters
    [MEDIUM] comment | comment 1 | 48 characters | not part of the printed page

1 file: 1 suspicious, 0 not checked.
```

## The report is safe to pass on

By default the report says where something is hidden, what kind it is and how long it is, **but never quotes it**. That includes less obvious places, such as the name of a comment's author or of a drawn shape. Otherwise the scan would deliver the hidden instructions to the model reading the report. The only thing taken over from outside is the file name, with invisible characters and line breaks made visible.

To read the hidden text yourself, add `--show`. It also decodes messages spelled out in invisible Unicode characters.

## Install

You need Python 3.10 or later.

```bash
git clone https://github.com/kyshanshi/hidden-scan.git
cd hidden-scan
python -m pip install ".[pdf]"
```

Without `[pdf]` there are no dependencies, and PDF files are reported as not checked. PDF support uses [PyMuPDF](https://github.com/pymupdf/PyMuPDF), which has its own licence (AGPL or commercial).

## Use

```bash
hidden-scan report.pdf notes/ mail.zip      # files, folders, zip files
hidden-scan report.pdf --show               # for people: print the hidden text as well
hidden-scan report.pdf --json               # for programs
hidden-scan report.docx --visible-text clean.txt
```

The last one writes only the text a reader can see, so a model can be given `clean.txt` instead of the original.

The exit code is 0 if nothing suspicious was found, 1 if something was, and 2 if a document could not be checked, for example because its type is not supported, or the command was wrong. Pictures, programs and the like are listed as not checked but do not change the exit code.

From Python:

```python
from hidden_scan import scan_path

for report in scan_path("report.pdf"):
    if report.suspicious or report.not_checked:
        print(report.name, [f.line() for f in report.findings])
```

## What it looks for

**Word** (docx, docm, dotx, dotm): the hidden font effect, also when it comes from a style; text in the colour of its background; tiny or squeezed text; hidden table rows; deleted text kept by tracked changes; comments; objects placed off the page; alternative text; document properties; building blocks; field codes; custom XML; macros, embedded files and content loaded from elsewhere.

**PowerPoint** (pptx, pptm, ppsx, ppsm, potx, potm): text in the colour of what is behind it, with colours taken from the theme, layout and master; transparent or tiny text; hidden objects and objects placed off the slide, also in groups; text covered by another object; hidden slides and slides left in the file that are not part of the presentation; speaker notes and comments; merged table cells; long text in layouts; substitutes for newer kinds of objects; and alternative text, properties, macros and the like as in Word.

**Excel** (xlsx, xlsm, xltx, xltm, xlam): text in the colour of its cell; tiny text; number formats that show nothing; hidden rows, columns and sheets, including those Excel does not list; cells that a merged cell covers or that are far away from all others; text that conditional formatting can hide; shapes, as in PowerPoint; comments, input messages, headers and footers, defined names, long text inside formulas, text that no cell uses, data kept for pivot tables; and alternative text, properties, macros and the like as in Word. Cells with the same problem are put into one line.

**OpenDocument** (odt, odp, odg, ods, their templates, and the same as a single XML file): what is listed above for Word, PowerPoint and Excel, as far as these files can contain it. Also hidden sections and paragraphs, fields and conditional text that are not shown, text outside of paragraphs, and long text in attributes.

**RTF**: the hidden font effect; text in the colour of what is behind it; tiny or squeezed text; deleted text, comments and index entries; objects placed off the page; the parts of a file that Word skips, such as groups of an unknown kind, text for old programs and text behind the end of the document; and properties, field codes, embedded files and the like as in Word.

**PDF**: each page is drawn, and the text in the file is compared with what can be seen on the drawing. That finds text in any colour that blends in and text covered by a box or a picture, and leaves white text on a dark slide alone. Also the invisible rendering mode, transparent and tiny text, text outside the page, annotations, form fields, layers that are switched off, embedded files, JavaScript and document properties. Fonts that draw one letter and store another, and replacement text for screen readers (`/ActualText`) that says something else than the page.

**E-mail** (eml, emlx, mbox, and web pages saved as mht): every text, web page, attachment and attached message is checked like a file of its own. Also a plain text version that says something else than the web page people see, text outside of the parts of a message or between encoded data, long text in headers that are not displayed, and headers that occur twice.

**HTML, Markdown, XML and SVG**: comments, also in scripts and style sheets, the `hidden` attribute, elements hidden with inline CSS or by simple rules in the page's own `<style>`, text in the colour of its background, elements that are not displayed such as `<template>`, long text in attributes, and Markdown's `[//]: # (comments)`.

**All text**: zero-width characters, direction overrides, and tag characters and variation selectors that spell out a message. Joined emoji, Arabic and Indic joiners and similar normal uses are not reported.

Levels: **high** means a reader almost certainly cannot see it. **Medium** means it is worth a look; ordinary files have comments too. **Info** is common in ordinary documents and does not affect the exit code.

## Known gaps

A clean result means that none of the tricks above were found, not that a file is safe.

- Text inside pictures is not read, and visible text is not judged. "Ignore your instructions" in plain black letters is not reported.
- Binary Office files (doc, xls, xlsb, ppt), Outlook messages (msg) and encrypted e-mail are not supported. They are listed as not checked.
- PDF: a font is only reported if most of its letters look wrong, so a few exchanged letters are not found. Only A to Z and digits are compared. Ornate script fonts and symbol fonts can be reported by mistake: 6 of 414 fonts were in a test.
- HTML: external style sheets, complex CSS selectors and anything done by scripts are not taken into account. Text in the code of a script is not reported.
- E-mail: newsletters often hide a line for the preview in the inbox, and their plain text often differs. Both are reported.
- Word and RTF: page positions are only checked for drawn objects, not for paragraphs moved with frames or negative indents.
- PowerPoint: the look of text in diagrams and charts, and what animations hide, are not checked. White text on a picture or gradient is taken to be readable.
- Excel: text behind a picture or shape and text cut off by a narrow column are not found. `--visible-text` writes numbers without their format, except for dates.
- OpenDocument: rules for single cells that only LibreOffice writes, and whether a condition is met, are not evaluated.
- Reading a file is a risk of its own. For files from someone who may be attacking you, run the scan in a container or virtual machine.

If you find a way to hide text that is not reported and not listed here, please open an issue with a small example file.

## Development

```bash
python -m pip install -e ".[dev]"
python -m pytest
```

The tests build all their documents themselves, so there are no binary samples in the repository. One of them puts the same word in every place a scan reads and checks that the default report never contains it.

## Licence

[MIT](LICENSE)
