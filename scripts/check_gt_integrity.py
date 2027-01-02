#!/usr/bin/env python3
"""Integrity gate for ground-truth exports, run before any metric is derived.

A corrupt GT poisons everything downstream silently: page counts, text lengths,
baselines and pixel deltas all inherit the corruption and look like converter
defects. The workbook-per-sheet duplication of issue #616 survived undetected
for exactly this reason — nothing validated the export itself.

Four checks cover problems seen in the reference corpus:

1. **Page periodicity** — render at low DPI, hash each page, and look for an
   exact repeating cycle. A GT exported once per worksheet but containing every
   worksheet produces a perfectly periodic page sequence. This is what would
   have caught #616 the day it was written.
2. **Page-count plausibility** — compare the page count against the number of
   visible XLSX sheets, assuming at least one page per visible sheet. Exclude
   hidden and very hidden sheets (#1065, #1211). Flag exact multiples of two
   or more visible sheets for inspection.
3. **Font census** — flag declared families without a matching name in the
   ``pdffonts`` listing. A name mismatch alone cannot establish substitution,
   embedding or lost emphasis.
4. **Implicit DOCX cell margins** — Writer can shift text horizontally in
   unstyled tables. Flag affected body tables for comparison with Word (#3187).

The gate rejects repeating page sequences and exports with fewer pages than
visible sheets. Other findings are advisory.

Usage:
    check_gt_integrity.py GT.pdf [--source FILE.xlsx|.docx|.pptx] [--json]

Uses ``pdftoppm``, ``pdffonts`` and, for the Writer advisory, ``pdfinfo``
from poppler-utils.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree

# A low-resolution raster makes the scan fast but can hide fine differences.
PERIODICITY_DPI = 20


def page_hashes(pdf: Path, dpi: int = PERIODICITY_DPI) -> list[str]:
    """One hash per page, from a low-DPI raster."""
    with tempfile.TemporaryDirectory() as tmp:
        prefix = Path(tmp) / "p"
        try:
            subprocess.run(
                ["pdftoppm", "-r", str(dpi), "-png", str(pdf), str(prefix)],
                capture_output=True,
                check=True,
            )
        except FileNotFoundError:
            sys.exit("pdftoppm not found — install poppler-utils.")
        except subprocess.CalledProcessError as error:
            sys.exit(f"pdftoppm failed on {pdf}: {error}")
        return [
            hashlib.sha256(page.read_bytes()).hexdigest()
            for page in sorted(Path(tmp).glob("p*.png"))
        ]


def detect_periodicity(hashes: list[str]) -> int | None:
    """The smallest cycle length the page sequence repeats on, if it repeats.

    Require at least four pages and an exact repeat of the entire sequence
    of raster hashes. An intentional alternation such as [A, B, A, B] also
    triggers this check if the corresponding low-resolution images match.
    """
    count = len(hashes)
    if count < 4:
        return None  # too short for a repeat to mean anything
    for period in range(1, count // 2 + 1):
        if count % period:
            continue
        if all(hashes[i] == hashes[i % period] for i in range(count)):
            return period
    return None


# `state` is optional on `<sheet>`; ECMA-376's ST_SheetState defaults it to
# `visible`. `veryHidden` differs from `hidden` only in keeping the sheet out
# of Excel's unhide dialog — neither ever reaches paper (issue #1065).
HIDDEN_SHEET_STATES = frozenset({"hidden", "veryhidden"})

# `<sheets>`, `<sheetPr>` and `<sheetView>` share the prefix, so the word
# boundary is what makes this select sheet declarations alone. The optional
# prefix group covers producers that write the main namespace explicitly.
SHEET_ELEMENT = re.compile(r"<(?:[\w.-]+:)?sheet\b[^>]*>")
SHEET_STATE_ATTRIBUTE = re.compile(r'\bstate\s*=\s*"([^"]*)"')


def sheet_states(workbook_xml: str) -> list[str]:
    """The visibility state of every sheet the workbook declares, in order."""
    states: list[str] = []
    for element in SHEET_ELEMENT.findall(workbook_xml):
        state = SHEET_STATE_ATTRIBUTE.search(element)
        states.append(state.group(1).strip().lower() if state else "visible")
    return states


def printable_sheet_count(workbook_xml: str) -> int:
    """Sheets Excel would put on paper: every declared sheet bar the hidden ones.

    Counting the hidden ones made this gate reject correct exports: a native
    export of a workbook with a hidden lookup sheet — an ordinary template
    shape — legitimately has fewer pages than the workbook declares sheets, and
    the gate called that INVALID (issue #1211).
    """
    return sum(
        1 for state in sheet_states(workbook_xml) if state not in HIDDEN_SHEET_STATES
    )


def hidden_sheet_count(workbook_xml: str) -> int:
    """Sheets the workbook hides, reported so a low page count explains itself."""
    return sum(
        1 for state in sheet_states(workbook_xml) if state in HIDDEN_SHEET_STATES
    )


def read_workbook_xml(source: Path) -> str | None:
    """`xl/workbook.xml` from an XLSX, or None for other or unreadable formats."""
    if source.suffix.lower() != ".xlsx":
        return None
    try:
        with zipfile.ZipFile(source) as archive:
            return archive.read("xl/workbook.xml").decode("utf-8", "replace")
    except (OSError, KeyError, zipfile.BadZipFile):
        return None


def declared_fonts(source: Path) -> set[str]:
    """Font families the source asks for, across the OOXML formats."""
    families: set[str] = set()
    try:
        archive = zipfile.ZipFile(source)
    except (OSError, zipfile.BadZipFile):
        return families
    with archive:
        for name in archive.namelist():
            if not name.endswith(".xml"):
                continue
            try:
                text = archive.read(name).decode("utf-8", "replace")
            except OSError:
                continue
            # XLSX `<name val="Calibri"/>`, DOCX `w:ascii`, DrawingML `typeface`.
            families.update(re.findall(r'<[a-z]*:?name val="([^"]+)"', text))
            families.update(re.findall(r'w:ascii="([^"]+)"', text))
            families.update(re.findall(r'typeface="([^"]+)"', text))
    return {f for f in families if f and not f.startswith("+")}


def embedded_fonts(pdf: Path) -> set[str]:
    """PDF font names without subset prefixes, regardless of embedding status.

    Read from ``pdffonts`` rather than ``mutool info -F``: the latter prints
    document metadata alongside the font list, and scraping names out of that
    picks up words from the Producer and Author strings.
    """
    try:
        result = subprocess.run(
            ["pdffonts", str(pdf)], capture_output=True, check=False
        )
    except FileNotFoundError:
        return set()
    families: set[str] = set()
    for line in result.stdout.decode("utf-8", "replace").splitlines()[2:]:
        name = line.split(" ", 1)[0].strip()
        if not name:
            continue
        # `BAAAAA+LiberationSerif` -> `LiberationSerif`
        families.add(name.split("+", 1)[-1])
    return families


def is_writer_export(pdf: Path) -> bool:
    """The producer alone also identifies exports from Calc and Impress."""
    try:
        info = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, check=True)
    except (OSError, subprocess.CalledProcessError):
        return False
    return bool(
        re.search(rb"^Creator:[ \t]+Writer[ \t]*\r?$", info.stdout, re.MULTILINE)
        and re.search(rb"^Producer:[ \t]+LibreOffice\b", info.stdout, re.MULTILINE)
    )


def implicit_margin_tables(source: Path) -> list[int]:
    """One-based indices among direct body tables, limited to the probed case."""
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    try:
        with zipfile.ZipFile(source) as archive:
            # Writer offsets the entire table in older compatibility modes.
            # See references/writer-cell-margins.md for the mode and style probes.
            parts = archive.namelist()
            if "word/settings.xml" in parts:
                settings = ElementTree.fromstring(archive.read("word/settings.xml"))
                modes = settings.findall(f".//{w}compatSetting[@{w}name='compatibilityMode']")
                if any(mode.get(w + "val") != "15" for mode in modes):
                    return []
            if "word/styles.xml" in parts:
                styles = ElementTree.fromstring(archive.read("word/styles.xml"))
                table_styles = styles.findall(f"{w}style[@{w}type='table']")
                if any(s.get(w + "default") in ("1", "true", "on") for s in table_styles):
                    return []
            document = ElementTree.fromstring(archive.read("word/document.xml"))
    except (OSError, LookupError, ValueError, zipfile.BadZipFile, ElementTree.ParseError):
        return []

    # A cell or row override makes a table-wide inference unsafe. Skip nested
    # tables too, since their insets have a different frame of reference.
    tables = document.findall(f"{w}body/{w}tbl")
    exclusions = ("tbl", "tblStyle", "tblCellMar", "tcMar")
    return [
        index
        for index, table in enumerate(tables, 1)
        if table.find(f"{w}tr/{w}tc") is not None
        and all(table.find(f".//{w}{tag}") is None for tag in exclusions)
    ]


def check(gt: Path, source: Path | None) -> dict:
    hashes = page_hashes(gt)
    period = detect_periodicity(hashes)
    result: dict = {
        "pages": len(hashes),
        "periodicity": period,
        "printable_worksheets": None,
        "hidden_worksheets": None,
        "font_substitutions": [],
        "invalid": False,
    }
    if period is not None:
        result["invalid"] = True

    if source is not None:
        workbook_xml = read_workbook_xml(source)
        if workbook_xml is not None:
            sheets = printable_sheet_count(workbook_xml)
            result["printable_worksheets"] = sheets
            result["hidden_worksheets"] = hidden_sheet_count(workbook_xml)
            if sheets:
                # Fewer pages than sheets cannot be a complete export.
                if len(hashes) < sheets:
                    result["invalid"] = True
                # An exact multiple is the duplication signature again.
                elif (
                    sheets > 1
                    and len(hashes) % sheets == 0
                    and len(hashes) // sheets > 1
                ):
                    result["suspicious_multiple"] = len(hashes) // sheets
        declared = declared_fonts(source)
        listed = embedded_fonts(gt)
        if declared and listed:
            # Retain the existing JSON key for possible family mismatches.
            result["font_substitutions"] = sorted(
                family for family in declared
                if not any(family.replace(" ", "") in name for name in listed)
            )
        if source.suffix.lower() == ".docx" and is_writer_export(gt):
            tables = implicit_margin_tables(source)
            if tables:
                result["writer_implicit_cell_margins"] = tables
    return result


def render_report(result: dict) -> str:
    lines = ["## GT integrity", "", f"Pages: {result['pages']}"]
    if result["printable_worksheets"] is not None:
        lines.append(f"Printable worksheets in source: {result['printable_worksheets']}")
    if result.get("hidden_worksheets"):
        lines.append(
            f"Hidden worksheets, which Excel never prints: {result['hidden_worksheets']}"
        )
    lines.append("")

    if result["periodicity"] is not None:
        lines += [
            f"**INVALID — page sequence repeats on a cycle of {result['periodicity']}.**",
            "",
            f"The page images repeat at {PERIODICITY_DPI} DPI, as in the duplicated",
            "workbook export in #616. Fine differences can disappear at this",
            "resolution. Verify the original pages before measuring.",
        ]
    elif result["invalid"]:
        lines += [
            "**INVALID — fewer pages than the source has printable worksheets.**",
            "",
            "The export cannot be complete, so page-indexed comparisons will be",
            "misaligned. Re-export before measuring.",
        ]
    else:
        lines.append("No structural corruption detected.")

    if result.get("suspicious_multiple"):
        lines += [
            "",
            f"Note: page count is exactly {result['suspicious_multiple']}x the "
            "worksheet count. Not conclusive on its own — check whether sheets "
            "genuinely span that many pages.",
        ]

    if result["font_substitutions"]:
        lines += [
            "",
            "## Possible font mismatches in the reference",
            "",
            "These declared families had no name match in the pdffonts listing.",
            "Some declarations may be unused. Name differences alone do not prove",
            "font substitutions or converter defects. Check the affected runs.",
            "",
        ]
        lines += [f"- {name}" for name in result["font_substitutions"]]
    if tables := result.get("writer_implicit_cell_margins"):
        label = "table" if len(tables) == 1 else "tables"
        lines += [
            "",
            "## LibreOffice Writer cell margins",
            "",
            f"Review body {label} {', '.join(map(str, tables))} (source order).",
            "Writer and Word can use different default cell margins in unstyled tables",
            "(#3187). Verify horizontal shifts against a Word export or a copy with",
            "explicit margins before attributing them to the converter.",
        ]
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("gt", type=Path)
    parser.add_argument("--source", type=Path, default=None)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()

    result = check(args.gt, args.source)
    print(json.dumps(result, indent=2) if args.json else render_report(result))
    return 1 if result["invalid"] else 0


if __name__ == "__main__":
    sys.exit(main())
