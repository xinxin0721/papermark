#!/usr/bin/env python3
"""Tests for docx-sanitizer — SDT unwrap (XML tree traversal)."""

import importlib.util
import os
import unittest

# Import module with hyphenated filename
_spec = importlib.util.spec_from_file_location(
    "docx_sanitizer",
    os.path.join(os.path.dirname(__file__), "docx-sanitizer.py"),
)
_mod = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_mod)
unwrap_sdt = _mod.unwrap_sdt


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

_BODY = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def _doc(inner: str) -> str:
    """Wrap *inner* XML in a <w:document> root with the w: namespace."""
    return f'<w:document {_BODY}>{inner}</w:document>'


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------

class TestUnwrapSdt(unittest.TestCase):

    # -- basic ---------------------------------------------------------------

    def test_basic_sdt_block(self):
        """Bare <w:sdt><w:sdtPr/><w:sdtContent>…</w:sdtContent></w:sdt>."""
        xml = _doc(
            '<w:sdt>'
            '<w:sdtPr/>'
            '<w:sdtContent>'
            '<w:p><w:r><w:t>Hello</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 1)
        self.assertIn('<w:t>Hello</w:t>', result)
        self.assertNotIn('<w:sdt>', result)
        self.assertNotIn('<w:sdtContent>', result)
        self.assertNotIn('w:sdt', result.lower().replace('xmlns:w=', ''))

    # -- attributes on tags --------------------------------------------------

    def test_sdt_with_attributes(self):
        """<w:sdt w:rsidR="…"> and <w:sdtContent w:foo="bar">."""
        xml = _doc(
            '<w:sdt w:rsidR="00112233">'
            '<w:sdtPr><w:rPr><w:b/></w:rPr></w:sdtPr>'
            '<w:sdtContent w:foo="bar">'
            '<w:p><w:r><w:t>Attrs</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 1)
        self.assertIn('<w:t>Attrs</w:t>', result)
        self.assertNotIn('w:sdt>', result)

    def test_sdt_pr_with_attributes(self):
        """Attributes on <w:sdtPr> itself."""
        xml = _doc(
            '<w:sdt>'
            '<w:sdtPr w:id="12345">'
            '<w:alias w:val="TOC"/>'
            '</w:sdtPr>'
            '<w:sdtContent>'
            '<w:p><w:r><w:t>TOC content</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 1)
        self.assertIn('TOC content', result)

    # -- whitespace / newlines -----------------------------------------------

    def test_newlines_between_tags(self):
        """Newlines and spaces between <w:sdt>, <w:sdtPr>, <w:sdtContent>."""
        xml = _doc(
            '\n  <w:sdt w:rsidR="00AB">\n'
            '    <w:sdtPr>\n'
            '      <w:rPr><w:b/></w:rPr>\n'
            '    </w:sdtPr>\n'
            '    <w:sdtContent w:foo="bar">\n'
            '      <w:p><w:r><w:t>NL</w:t></w:r></w:p>\n'
            '    </w:sdtContent>\n'
            '  </w:sdt>\n'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 1)
        self.assertIn('<w:t>NL</w:t>', result)
        self.assertNotIn('w:sdt>', result)

    # -- multi-paragraph content ---------------------------------------------

    def test_multiple_paragraphs(self):
        """Multiple <w:p> inside <w:sdtContent> must keep their order."""
        xml = _doc(
            '<w:sdt>'
            '<w:sdtPr/>'
            '<w:sdtContent>'
            '<w:p><w:r><w:t>Para1</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Para2</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Para3</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 1)
        self.assertIn('Para1', result)
        self.assertIn('Para2', result)
        self.assertIn('Para3', result)
        # Order preserved
        self.assertLess(result.index('Para1'), result.index('Para2'))
        self.assertLess(result.index('Para2'), result.index('Para3'))

    # -- nested SDT ----------------------------------------------------------

    def test_nested_sdt(self):
        """Inner and outer SDT blocks should both be unwrapped."""
        xml = _doc(
            '<w:sdt>'
            '<w:sdtPr/>'
            '<w:sdtContent>'
            '<w:sdt>'
            '<w:sdtPr/>'
            '<w:sdtContent>'
            '<w:p><w:r><w:t>Inner</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
            '</w:sdtContent>'
            '</w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 2)
        self.assertIn('Inner', result)
        self.assertNotIn('w:sdt>', result)

    # -- multiple SDT blocks -------------------------------------------------

    def test_multiple_sdt_blocks(self):
        """Several sibling SDT blocks."""
        xml = _doc(
            '<w:sdt><w:sdtPr/><w:sdtContent>'
            '<w:p><w:r><w:t>Block1</w:t></w:r></w:p>'
            '</w:sdtContent></w:sdt>'
            '<w:sdt><w:sdtPr/><w:sdtContent>'
            '<w:p><w:r><w:t>Block2</w:t></w:r></w:p>'
            '</w:sdtContent></w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 2)
        self.assertIn('Block1', result)
        self.assertIn('Block2', result)

    # -- SDT mixed with other content ----------------------------------------

    def test_sdt_among_other_paragraphs(self):
        """Non-SDT siblings must be preserved."""
        xml = _doc(
            '<w:p><w:r><w:t>Before</w:t></w:r></w:p>'
            '<w:sdt><w:sdtPr/><w:sdtContent>'
            '<w:p><w:r><w:t>Inside</w:t></w:r></w:p>'
            '</w:sdtContent></w:sdt>'
            '<w:p><w:r><w:t>After</w:t></w:r></w:p>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 1)
        self.assertIn('Before', result)
        self.assertIn('Inside', result)
        self.assertIn('After', result)
        self.assertLess(result.index('Before'), result.index('Inside'))
        self.assertLess(result.index('Inside'), result.index('After'))

    # -- malformed XML -------------------------------------------------------

    def test_malformed_xml_returns_original(self):
        """Completely broken XML must be returned unchanged."""
        bad = '<w:document xmlns:w="x"><w:sdt><unclosed>'
        result, count = unwrap_sdt(bad)
        self.assertEqual(count, 0)
        self.assertEqual(result, bad)

    def test_malformed_nested_returns_original(self):
        """Broken XML inside an SDT block — entire content returned as-is."""
        bad = '<w:document xmlns:w="x"><w:sdt><w:sdtPr/><w:sdtContent><broken</w:sdtContent></w:sdt></w:document>'
        result, count = unwrap_sdt(bad)
        self.assertEqual(count, 0)
        self.assertEqual(result, bad)

    # -- no SDT / edge cases -------------------------------------------------

    def test_no_sdt_returns_unchanged(self):
        """XML without any SDT → count 0, content untouched."""
        xml = _doc('<w:p><w:r><w:t>No SDT</w:t></w:r></w:p>')
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 0)
        self.assertEqual(result, xml)

    def test_no_sdt_keyword_early_exit(self):
        """When 'w:sdt' is not in the string at all, skip parsing entirely."""
        plain = '<w:document xmlns:w="x"><w:p/></w:document>'
        result, count = unwrap_sdt(plain)
        self.assertEqual(count, 0)
        self.assertEqual(result, plain)

    def test_sdt_in_other_namespace_not_affected(self):
        """Elements named sdt in a different namespace must be left alone."""
        xml = '<root xmlns:z="urn:other"><z:sdt><z:sdtContent>keep</z:sdtContent></z:sdt></root>'
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 0)
        # z:sdt still present
        self.assertIn('z:sdt', result)

    def test_google_docs_toc_sdt(self):
        """Realistic Google Docs TOC SDT with alias and docPart."""
        xml = _doc(
            '<w:sdt w:rsidR="00F60A70">'
            '<w:sdtPr>'
            '<w:rPr><w:rStyle w:val="TOCHeading"/></w:rPr>'
            '<w:alias w:val="TOC"/>'
            '<w:docPart><w:docPartGallery w:val="Table of Contents"/></w:docPart>'
            '</w:sdtPr>'
            '<w:sdtContent>'
            '<w:p><w:r><w:t>Table of Contents</w:t></w:r></w:p>'
            '<w:p><w:hyperlink><w:r><w:t>Chapter 1</w:t></w:r></w:hyperlink></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 1)
        self.assertIn('Table of Contents', result)
        self.assertIn('Chapter 1', result)

    def test_deeply_nested_sdt(self):
        """Three levels of nested SDT."""
        xml = _doc(
            '<w:sdt><w:sdtPr/><w:sdtContent>'
            '<w:sdt><w:sdtPr/><w:sdtContent>'
            '<w:sdt><w:sdtPr/><w:sdtContent>'
            '<w:p><w:r><w:t>Deep</w:t></w:r></w:p>'
            '</w:sdtContent></w:sdt>'
            '</w:sdtContent></w:sdt>'
            '</w:sdtContent></w:sdt>'
        )
        result, count = unwrap_sdt(xml)
        self.assertEqual(count, 3)
        self.assertIn('Deep', result)


if __name__ == '__main__':
    unittest.main()
