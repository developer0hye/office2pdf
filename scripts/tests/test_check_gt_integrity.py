"""Tests for the GT integrity gate.

The periodicity cases are modelled on issue #616, the duplication this gate
exists to catch.
"""

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import check_gt_integrity
from check_gt_integrity import (
    check,
    detect_periodicity,
    hidden_sheet_count,
    printable_sheet_count,
    read_workbook_xml,
    render_report,
)

PROJECT_ROOT = Path(__file__).resolve().parents[2]
# A real two-sheet probe workbook whose lookup sheet is `state="hidden"`,
# committed for issue #1065.
HIDDEN_SHEET_WORKBOOK = (
    PROJECT_ROOT / "tests" / "fixtures" / "xlsx" / "issue_1065_hidden_sheet_probe.xlsx"
)


def workbook_declaring(sheets: str) -> str:
    """An `xl/workbook.xml` whose `<sheets>` block is `sheets`.

    The surrounding elements are the ones Excel for Mac actually writes, so the
    sheet scan is exercised against a document that also carries `<workbookPr>`,
    `<bookViews>` and `<sheetPr>`-adjacent names it must not mistake for sheets.
    """
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<fileVersion appName="xl" lastEdited="7"/>'
        '<workbookPr defaultThemeVersion="202300"/>'
        '<bookViews><workbookView xWindow="640" yWindow="700"/></bookViews>'
        f"<sheets>{sheets}</sheets>"
        '<calcPr calcId="181029"/>'
        "</workbook>"
    )


# The workbook of issue #1211: two visible sheets and a hidden lookup sheet.
GIFT_TRACKER_SHEETS = (
    '<sheet name="Start" sheetId="1" state="visible" r:id="rId3"/>'
    '<sheet name="Gift budget and tracker" sheetId="2" state="visible" r:id="rId4"/>'
    '<sheet name="Data" sheetId="3" state="hidden" r:id="rId5"/>'
)


def write_workbook(directory: Path, name: str, sheets: str) -> Path:
    """A minimal but openable XLSX declaring `sheets`."""
    source = directory / name
    with zipfile.ZipFile(source, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook_declaring(sheets))
    return source


class PeriodicityTest(unittest.TestCase):
    def test_detects_a_workbook_exported_once_per_sheet(self):
        # Issue #616: three sheets, each export carrying all three pages.
        self.assertEqual(detect_periodicity(["a", "b", "c"] * 3), 3)

    def test_detects_every_page_identical(self):
        self.assertEqual(detect_periodicity(["a"] * 6), 1)

    def test_distinct_pages_are_not_periodic(self):
        self.assertIsNone(detect_periodicity(["a", "b", "c", "d", "e"]))

    def test_a_repeated_layout_alone_is_not_periodic(self):
        # Two pages sharing a layout is ordinary; only a whole-sequence repeat
        # counts, or every deck with a section divider would fail the gate.
        self.assertIsNone(detect_periodicity(["a", "b", "a", "c", "d", "e"]))

    def test_short_documents_are_never_flagged(self):
        # A 2-page doc whose pages match is far more likely a real duplicate
        # slide than a corrupt export; too little evidence either way.
        self.assertIsNone(detect_periodicity(["a", "a"]))

    def test_partial_trailing_cycle_is_not_periodic(self):
        # A sequence that starts to repeat but does not complete the cycle is
        # not a duplicated export.
        self.assertIsNone(detect_periodicity(["a", "b", "c", "a", "b"]))


class ReportTest(unittest.TestCase):
    def test_periodic_gt_is_called_invalid_and_says_why(self):
        report = render_report(
            {"pages": 9, "periodicity": 3, "printable_worksheets": 3,
             "hidden_worksheets": 0, "font_substitutions": [], "invalid": True}
        )
        self.assertIn("INVALID", report)
        self.assertIn("#616", report)
        self.assertIn("20 DPI", report)
        self.assertIn("verify", report.lower())

    def test_clean_gt_says_so(self):
        report = render_report(
            {"pages": 5, "periodicity": None, "printable_worksheets": None,
             "hidden_worksheets": None, "font_substitutions": [], "invalid": False}
        )
        self.assertIn("No structural corruption", report)

    def test_declared_fonts_without_name_matches_need_verification(self):
        report = render_report(
            {"pages": 2, "periodicity": None, "printable_worksheets": 1,
             "hidden_worksheets": 0, "font_substitutions": ["Calibri"],
             "invalid": False}
        )
        self.assertIn("not", report)
        self.assertIn("converter defects", report)
        self.assertIn("Calibri", report)
        self.assertIn("pdffonts", report)
        self.assertIn("unused", report)
        self.assertIn("possible", report.lower())

    def test_the_page_count_line_names_the_printable_sheets(self):
        # "Worksheets declared by source" would be a lie once the hidden ones
        # are excluded, and the operator needs to see why the count dropped.
        report = render_report(
            {"pages": 2, "periodicity": None, "printable_worksheets": 2,
             "hidden_worksheets": 1, "font_substitutions": [], "invalid": False}
        )
        self.assertIn("Printable worksheets in source: 2", report)
        self.assertIn("1", report.split("Printable worksheets")[1])
        self.assertIn("hidden", report.lower())

    def test_a_workbook_with_no_hidden_sheets_says_nothing_about_them(self):
        report = render_report(
            {"pages": 3, "periodicity": None, "printable_worksheets": 3,
             "hidden_worksheets": 0, "font_substitutions": [], "invalid": False}
        )
        self.assertNotIn("hidden", report.lower())


class PeriodicityLimitTest(unittest.TestCase):
    def test_strict_alternation_is_flagged_and_this_is_a_known_limit(self):
        # Intentional alternation can also repeat the low-resolution hashes.
        self.assertEqual(detect_periodicity(["a", "b"] * 3), 2)


class WriterTestCase(unittest.TestCase):
    writer = b"Creator:         Writer\nProducer:        LibreOffice 24.2\n"

    def variant(self, part, old, new, source=None):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        out = Path(directory.name) / "manifest.DOCX"
        with zipfile.ZipFile(source or self.source) as src, zipfile.ZipFile(out, "w") as dst:
            self.assertIn(old, src.read(part).decode())
            for name in src.namelist():
                data = src.read(name)
                if name == part:
                    data = data.replace(old.encode(), new.encode())
                dst.writestr(name, data)
        return out

    def gate(self, source, info=writer, pages=1):
        with (
            mock.patch.object(check_gt_integrity, "page_hashes", return_value=["a"] * pages),
            mock.patch.object(check_gt_integrity, "embedded_fonts", return_value=set()),
            mock.patch.object(check_gt_integrity.subprocess, "run") as pdfinfo,
        ):
            if isinstance(info, Exception):
                pdfinfo.side_effect = info
            else:
                pdfinfo.return_value = mock.Mock(returncode=0, stdout=info)
            return check(Path("manifest.pdf"), source)


class WriterBlankLineTest(WriterTestCase):
    source = PROJECT_ROOT / "tests/fixtures/docx/issue-3190-writer-short-blank.docx"
    key = "writer_reduced_line_spacing"
    part = "word/document.xml"
    spacing = 'w:line="120" w:lineRule="auto"'

    def test_writer_flags_the_blank_line_without_changing_structural_checks(self):
        result = self.gate(self.source)
        self.assertEqual(result.get(self.key), [2])
        self.assertFalse(result["invalid"])
        report = render_report(result)
        self.assertIn("LibreOffice Writer", report)
        self.assertIn("body paragraph 2", report)
        self.assertIn("Word", report)
        self.assertIn("#3190", report)
        self.assertTrue(self.gate(self.source, pages=4)["invalid"])
        self.assertNotIn(self.key, self.gate(self.source, b"Creator: Word\nProducer: Word\n"))

    def test_only_positive_explicit_multiples_below_one_line(self):
        for rule in ("exact", "atLeast"):
            doc = self.variant(self.part, self.spacing, self.spacing.replace("auto", rule))
            self.assertNotIn(self.key, self.gate(doc))
        for line in ("0", "-5", "240", "264", "invalid", "1_20", "9" * 5000):
            doc = self.variant(self.part, self.spacing, self.spacing.replace("120", line))
            self.assertNotIn(self.key, self.gate(doc))
        doc = self.variant(self.part, self.spacing, 'w:line="120"')
        self.assertNotIn(self.key, self.gate(doc))
        doc = self.variant(self.part, self.spacing, self.spacing.replace("120", "239"))
        self.assertEqual(self.gate(doc).get(self.key), [2])

    def test_alignment_changes_which_blank_lines_need_review(self):
        for align in ("center", "both", "right", "end", "distribute"):
            with self.subTest(align=align):
                mark = '<w:rPr><w:sz w:val="96"/>'
                doc = self.variant(self.part, mark, f'<w:jc w:val="{align}"/>' + mark)
                self.assertNotIn(self.key, self.gate(doc))
                short = self.variant(self.part, 'w:line="120"', 'w:line="60"', doc)
                self.assertEqual(self.gate(short).get(self.key), [2])

    def test_unwrapped_picture_alone_can_move_the_next_line_in_the_other_direction(self):
        picture = self.source.with_name("issue-3184-floating-picture-mark.docx")
        self.assertNotIn(self.key, self.gate(picture))
        doc = self.variant(self.part, 'w:line="240"', 'w:line="120"', picture)
        self.assertEqual(self.gate(doc).get(self.key), [2])
        with zipfile.ZipFile(doc) as src:
            xml = src.read(self.part).decode()
        pic = xml[xml.index("<pic:pic>"):xml.index("</pic:pic>") + len("</pic:pic>")]
        for old, new in (
            ("<w:drawing>", "<w:t>On this line</w:t><w:drawing>"),
            ("<wp:wrapNone/>", '<wp:wrapSquare wrapText="bothSides"/>'),
            ("wp:anchor", "wp:inline"),
            (pic, f"<wpg:wgp>{pic}</wpg:wgp>"),
        ):
            with self.subTest(new=new[:30]):
                self.assertNotIn(self.key, self.gate(self.variant(self.part, old, new, doc)))

    def test_excludes_paragraphs_with_content_and_complex_layout(self):
        end = "</w:pPr></w:p>"
        empty = self.variant(self.part, end, "</w:pPr><w:r><w:t/></w:r></w:p>")
        self.assertEqual(self.gate(empty).get(self.key), [2])
        for run in ("<w:br/>", "<w:tab/>", '<w:t xml:space="preserve"> </w:t>',
                    "<w:t>Note</w:t>", "<w:instrText> PAGE </w:instrText>"):
            with self.subTest(run=run):
                doc = self.variant(self.part, end, f"</w:pPr><w:r>{run}</w:r></w:p>")
                self.assertNotIn(self.key, self.gate(doc))
        for prop in ("<w:numPr/>", "<w:framePr/>", "<w:bidi/>"):
            doc = self.variant(self.part, "<w:pPr>", "<w:pPr>" + prop)
            self.assertNotIn(self.key, self.gate(doc))

    def test_counts_only_direct_paragraphs_and_keeps_both_writer_findings(self):
        blank = f"<w:p><w:pPr><w:spacing {self.spacing}/></w:pPr></w:p>"
        table = f"<w:tbl><w:tr><w:tc>{blank}</w:tc></w:tr></w:tbl>"
        doc = self.variant(self.part, "<w:body>", "<w:body>" + table + blank)
        result = self.gate(doc)
        self.assertEqual(result.get(self.key), [1, 3])
        self.assertEqual(result.get("writer_implicit_cell_margins"), [1])
        self.assertIn("body paragraphs 1, 3", render_report(result))
        legacy = self.variant("word/settings.xml", 'w:val="15"', 'w:val="12"', doc)
        result = self.gate(legacy)
        self.assertEqual(result.get(self.key), [1, 3])
        self.assertNotIn("writer_implicit_cell_margins", result)

    def test_respects_inherited_alignment_spacing_and_direct_overrides(self):
        base = (
            '<w:style w:type="paragraph" w:styleId="Base">'
            '<w:pPr><w:spacing w:line="60" w:lineRule="auto"/>'
            '<w:jc w:val="both"/></w:pPr></w:style>'
        )
        styles = self.variant(
            "word/styles.xml", "</w:style>", '<w:basedOn w:val="Base"/></w:style>' + base
        )
        self.assertNotIn(self.key, self.gate(styles))
        inherited = self.variant(self.part, self.spacing, "", styles)
        self.assertEqual(self.gate(inherited).get(self.key), [2])
        mark = '<w:rPr><w:sz w:val="96"/>'
        left = self.variant(self.part, mark, '<w:jc w:val="start"/>' + mark, styles)
        self.assertEqual(self.gate(left).get(self.key), [2])

    def test_document_defaults_and_incomplete_style_chains(self):
        blank = self.variant(self.part, self.spacing, "")
        defaults = f"<w:pPrDefault><w:pPr><w:spacing {self.spacing}/></w:pPr></w:pPrDefault>"
        doc = self.variant("word/styles.xml", "<w:pPrDefault/>", defaults, blank)
        self.assertEqual(self.gate(doc).get(self.key), [2])
        for name in ("Normal", "Missing"):
            broken = self.variant(
                "word/styles.xml", "</w:style>", f'<w:basedOn w:val="{name}"/></w:style>', doc
            )
            self.assertNotIn(self.key, self.gate(broken))


class WriterMarginTest(WriterTestCase):
    """Only a Writer export can show Writer's default cell inset (#3187)."""

    source = PROJECT_ROOT / "tests/fixtures/docx/issue-3187-implicit-cell-margins.docx"
    key = "writer_implicit_cell_margins"

    def test_writer_annotates_the_unstyled_table_without_invalidating_the_export(self):
        result = self.gate(self.source)
        self.assertEqual(result.get(self.key), [1])
        self.assertFalse(result["invalid"])
        report = render_report(result)
        self.assertIn("LibreOffice Writer", report)
        self.assertIn("cell margins", report)
        self.assertIn("Word", report)
        self.assertTrue(self.gate(self.source, pages=4)["invalid"])

    def test_requires_evidence_of_both_the_creator_and_producer(self):
        for metadata in (
            b"Creator: Microsoft Word\nProducer: Microsoft Word\n",
            b"Creator: Calc\nProducer: LibreOffice 24.2\n",
            b"Creator: Writer\nProducer: Other\n",
            b"Title: Writer\nProducer: LibreOffice 24.2\n",
            FileNotFoundError("pdfinfo"),
        ):
            with self.subTest(metadata=metadata):
                self.assertNotIn(self.key, self.gate(self.source, metadata))

    def test_direct_margins_and_table_styles_prevent_a_warning(self):
        for tag, child in (
            ("tblPr", '<w:tblCellMar><w:left w:w="0" w:type="dxa"/></w:tblCellMar>'),
            ("tcPr", '<w:tcMar><w:start w:w="108" w:type="dxa"/></w:tcMar>'),
            ("tblPr", '<w:tblStyle w:val="Grid"/>'),
        ):
            with self.subTest(child=child):
                start = f"<w:{tag}>"
                doc = self.variant("word/document.xml", start, start + child)
                self.assertNotIn(self.key, self.gate(doc))
        normal = (
            '<w:style w:type="table" w:default="1" w:styleId="TableNormal">'
            '<w:name w:val="Normal Table"/></w:style>'
        )
        doc = self.variant("word/styles.xml", "</w:styles>", normal + "</w:styles>")
        self.assertNotIn(self.key, self.gate(doc))

    def test_only_identifies_the_affected_body_tables_in_source_order(self):
        first = (
            '<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>'
            '<w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
        )
        doc = self.variant("word/document.xml", "<w:tbl>", first + "<w:tbl>")
        self.assertEqual(self.gate(doc).get(self.key), [2])

    def test_legacy_modes_shift_the_table_and_omitting_the_mode_does_not(self):
        part = "word/settings.xml"
        legacy = self.variant(part, 'w:val="15"', 'w:val="14"')
        self.assertNotIn(self.key, self.gate(legacy))
        with zipfile.ZipFile(self.source) as src:
            xml = src.read(part).decode()
        compat = xml[xml.index("<w:compat>"):xml.index("</w:compat>") + len("</w:compat>")]
        self.assertEqual(self.gate(self.variant(part, compat, "")).get(self.key), [1])

    def test_unreadable_table_markup_leaves_the_structural_checks_alone(self):
        for part, old, new in (
            ("word/document.xml", "</w:tbl>", ""),
            ("word/styles.xml", 'encoding="UTF-8"', 'encoding="unknown-encoding"'),
            ("word/settings.xml", "</w:settings>", ""),
        ):
            with self.subTest(part=part):
                doc = self.variant(part, old, new)
                self.assertNotIn(self.key, self.gate(doc))
                self.assertTrue(self.gate(doc, pages=4)["invalid"])

    def test_no_table_wide_inference_from_nested_tables_or_row_overrides(self):
        for start, child in (
            ("<w:tr>", "<w:tblPrEx><w:tblCellMar/></w:tblPrEx>"),
            ("</w:tcPr>", "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"),
        ):
            with self.subTest(child=child):
                doc = self.variant("word/document.xml", start, start + child)
                self.assertNotIn(self.key, self.gate(doc))


class SheetVisibilityTest(unittest.TestCase):
    """Excel never prints a hidden sheet (#1065), so the gate must not count it.

    Counting them declared a correct native export INVALID for every workbook
    carrying a hidden lookup sheet (#1211).
    """

    def test_the_gift_tracker_shape_counts_only_its_visible_sheets(self):
        # Two visible sheets plus a hidden `Data` lookup sheet: the workbook of
        # issue #1211, whose correct native export is two pages.
        self.assertEqual(printable_sheet_count(workbook_declaring(GIFT_TRACKER_SHEETS)), 2)
        self.assertEqual(hidden_sheet_count(workbook_declaring(GIFT_TRACKER_SHEETS)), 1)

    def test_very_hidden_sheets_are_not_printed_either(self):
        # `veryHidden` also keeps the sheet out of the unhide dialog; both
        # states stay off paper.
        sheets = (
            '<sheet name="Report" sheetId="1" r:id="rId1"/>'
            '<sheet name="Lookups" sheetId="2" state="veryHidden" r:id="rId2"/>'
        )
        self.assertEqual(printable_sheet_count(workbook_declaring(sheets)), 1)
        self.assertEqual(hidden_sheet_count(workbook_declaring(sheets)), 1)

    def test_a_sheet_without_a_state_attribute_is_visible(self):
        # ST_SheetState defaults to `visible`; Excel omits the attribute for
        # every sheet it has never hidden.
        sheets = (
            '<sheet name="Jan" sheetId="1" r:id="rId1"/>'
            '<sheet name="Feb" sheetId="2" r:id="rId2"/>'
        )
        self.assertEqual(printable_sheet_count(workbook_declaring(sheets)), 2)
        self.assertEqual(hidden_sheet_count(workbook_declaring(sheets)), 0)

    def test_an_all_visible_workbook_still_counts_every_sheet(self):
        # The truncation check has to keep its teeth: nothing here is hidden,
        # so all four sheets must be demanded of the export.
        sheets = "".join(
            f'<sheet name="Q{quarter}" sheetId="{quarter}" state="visible" r:id="rId{quarter}"/>'
            for quarter in range(1, 5)
        )
        self.assertEqual(printable_sheet_count(workbook_declaring(sheets)), 4)

    def test_a_workbook_hiding_everything_reports_no_printable_sheet(self):
        sheets = (
            '<sheet name="A" sheetId="1" state="hidden" r:id="rId1"/>'
            '<sheet name="B" sheetId="2" state="veryHidden" r:id="rId2"/>'
        )
        self.assertEqual(printable_sheet_count(workbook_declaring(sheets)), 0)

    def test_the_scan_ignores_elements_that_merely_start_with_sheet(self):
        # `<sheets>`, `<sheetPr>` and `<sheetView>` all share the prefix; only
        # `<sheet>` itself declares one.
        sheets = (
            '<sheet name="Only" sheetId="1" r:id="rId1"><sheetPr codeName="Sheet1"/>'
            "</sheet>"
        )
        self.assertEqual(printable_sheet_count(workbook_declaring(sheets)), 1)

    def test_an_element_merely_ending_in_sheet_is_not_a_declaration(self):
        # The prefix group must require a colon, or `<worksheet>` would count.
        sheets = '<sheet name="Only" sheetId="1" r:id="rId1"/><worksheet name="x"/>'
        self.assertEqual(printable_sheet_count(workbook_declaring(sheets)), 1)

    def test_a_namespace_prefixed_sheet_element_still_counts(self):
        # Some producers write `xl/workbook.xml` with an explicit prefix rather
        # than a default namespace.
        sheets = (
            '<x:sheet name="Visible" sheetId="1" xmlns:x="urn:main"/>'
            '<x:sheet name="Lookup" sheetId="2" state="hidden" xmlns:x="urn:main"/>'
        )
        self.assertEqual(printable_sheet_count(workbook_declaring(sheets)), 1)
        self.assertEqual(hidden_sheet_count(workbook_declaring(sheets)), 1)

    def test_a_real_workbook_with_a_hidden_sheet_reads_one_printable_sheet(self):
        self.assertTrue(
            HIDDEN_SHEET_WORKBOOK.is_file(), f"missing fixture {HIDDEN_SHEET_WORKBOOK}"
        )
        workbook_xml = read_workbook_xml(HIDDEN_SHEET_WORKBOOK)
        self.assertIsNotNone(workbook_xml)
        self.assertEqual(printable_sheet_count(workbook_xml), 1)
        self.assertEqual(hidden_sheet_count(workbook_xml), 1)

    def test_a_non_xlsx_source_yields_no_workbook_part(self):
        self.assertIsNone(read_workbook_xml(Path("deck.pptx")))


class PageCountGateTest(unittest.TestCase):
    """The gate's verdict, with the raster step stubbed so no poppler is needed."""

    def gate(self, source: Path, pages: int) -> dict:
        with mock.patch.object(
            check_gt_integrity,
            "page_hashes",
            return_value=[f"page-{index}" for index in range(pages)],
        ):
            return check(Path("gt.pdf"), source)

    def test_a_correct_export_of_a_workbook_with_a_hidden_sheet_is_valid(self):
        # Issue #1211: three declared sheets, one hidden, and a native export of
        # exactly two pages — which is right.
        with tempfile.TemporaryDirectory() as directory:
            source = write_workbook(Path(directory), "tracker.xlsx", GIFT_TRACKER_SHEETS)
            result = self.gate(source, pages=2)
        self.assertFalse(result["invalid"])
        self.assertEqual(result["printable_worksheets"], 2)
        self.assertEqual(result["hidden_worksheets"], 1)
        self.assertNotIn("INVALID", render_report(result))

    def test_a_truncated_export_of_an_all_visible_workbook_still_fails(self):
        # The check the fix must not weaken: nothing is hidden, so two pages
        # cannot be a complete export of three sheets.
        sheets = (
            '<sheet name="Start" sheetId="1" state="visible" r:id="rId3"/>'
            '<sheet name="Gift budget and tracker" sheetId="2" state="visible" r:id="rId4"/>'
            '<sheet name="Data" sheetId="3" state="visible" r:id="rId5"/>'
        )
        with tempfile.TemporaryDirectory() as directory:
            source = write_workbook(Path(directory), "tracker.xlsx", sheets)
            result = self.gate(source, pages=2)
        self.assertTrue(result["invalid"])
        self.assertIn("INVALID", render_report(result))

    def test_a_hidden_sheet_does_not_hide_a_truncated_export(self):
        # One hidden sheet of four, so two printable sheets are still expected
        # and a one-page export is still short.
        sheets = (
            '<sheet name="Start" sheetId="1" r:id="rId1"/>'
            '<sheet name="Detail" sheetId="2" r:id="rId2"/>'
            '<sheet name="Data" sheetId="3" state="hidden" r:id="rId3"/>'
        )
        with tempfile.TemporaryDirectory() as directory:
            source = write_workbook(Path(directory), "tracker.xlsx", sheets)
            result = self.gate(source, pages=1)
        self.assertTrue(result["invalid"])

    def test_the_duplication_signature_is_measured_against_printable_sheets(self):
        # Issue #616 again, in a workbook that also hides a lookup sheet: two
        # printable sheets exported once per sheet give four distinct pages.
        with tempfile.TemporaryDirectory() as directory:
            source = write_workbook(Path(directory), "tracker.xlsx", GIFT_TRACKER_SHEETS)
            result = self.gate(source, pages=4)
        self.assertEqual(result["suspicious_multiple"], 2)


if __name__ == "__main__":
    unittest.main()
