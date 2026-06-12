"""Tests for unwrap_sdt — XML-level SDT unwrapping in docx-sanitizer."""

import os
import sys
import tempfile
import logging
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(__file__))

# The module has a hyphen so we use importlib
import importlib
sanitizer = importlib.import_module("docx-sanitizer")

unwrap_sdt = sanitizer.unwrap_sdt
_unwrap_sdt_in_element = sanitizer._unwrap_sdt_in_element
W_NS = sanitizer.W_NS


def _write_xml(content: str) -> str:
    """Write XML content to a temp file, return path."""
    fd, path = tempfile.mkstemp(suffix='.xml')
    os.write(fd, content.encode('utf-8'))
    os.close(fd)
    return path


def _read_xml(path: str) -> str:
    with open(path, 'r', encoding='utf-8') as f:
        return f.read()


def _parse_and_find_tags(path: str, tag: str) -> list:
    """Parse XML file, return all elements with the given local tag."""
    tree = ET.parse(path)
    root = tree.getroot()
    return root.findall(f'.//{{{W_NS}}}{tag}')


class TestBasicUnwrap:
    """Basic SDT unwrap without attributes."""

    def test_simple_sdt(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            # SDT should be gone
            assert _parse_and_find_tags(path, 'sdt') == []
            # Paragraph should remain
            paras = _parse_and_find_tags(path, 'p')
            assert len(paras) == 1
        finally:
            os.unlink(path)

    def test_no_sdt(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p><w:r><w:t>No SDT</w:t></w:r></w:p></w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 0
        finally:
            os.unlink(path)


class TestAttributesOnTags:
    """SDT elements with attributes (Word/Google Docs exports)."""

    def test_sdt_with_rsid_attribute(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt w:rsidR="00A77B3E" w:rsidRDefault="00A77B3E">'
            '<w:sdtPr><w:id w:val="123"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Content</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            assert _parse_and_find_tags(path, 'sdt') == []
            paras = _parse_and_find_tags(path, 'p')
            assert len(paras) == 1
            # Verify text preserved
            tree = ET.parse(path)
            texts = [t.text for t in tree.getroot().iter(f'{{{W_NS}}}t') if t.text]
            assert 'Content' in texts
        finally:
            os.unlink(path)

    def test_sdtcontent_with_attributes(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt>'
            '<w:sdtPr><w:id w:val="5"/></w:sdtPr>'
            '<w:sdtContent w:foo="bar">'
            '<w:p><w:r><w:t>Attributed content</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            assert _parse_and_find_tags(path, 'sdt') == []
            texts = []
            tree = ET.parse(path)
            for t in tree.getroot().iter(f'{{{W_NS}}}t'):
                if t.text:
                    texts.append(t.text)
            assert 'Attributed content' in texts
        finally:
            os.unlink(path)


class TestWhitespaceAndNewlines:
    """SDT blocks with whitespace/newlines between tags."""

    def test_newlines_between_tags(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n'
            '<w:body>\n'
            '<w:sdt w:rsidR="001">\n'
            '  <w:sdtPr>\n'
            '    <w:id w:val="99"/>\n'
            '  </w:sdtPr>\n'
            '  <w:sdtContent>\n'
            '    <w:p><w:r><w:t>Newline test</w:t></w:r></w:p>\n'
            '  </w:sdtContent>\n'
            '</w:sdt>\n'
            '</w:body>\n'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            assert _parse_and_find_tags(path, 'sdt') == []
            tree = ET.parse(path)
            texts = [t.text for t in tree.getroot().iter(f'{{{W_NS}}}t') if t.text]
            assert 'Newline test' in texts
        finally:
            os.unlink(path)

    def test_mixed_whitespace(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '  <w:sdt>\t\n'
            '    <w:sdtPr><w:id w:val="7"/></w:sdtPr>\r\n'
            '    <w:sdtContent>\n'
            '      <w:p><w:r><w:t>Mixed WS</w:t></w:r></w:p>\n'
            '    </w:sdtContent>\n'
            '  </w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            assert _parse_and_find_tags(path, 'sdt') == []
        finally:
            os.unlink(path)


class TestMultipleAndNestedContent:
    """Multiple SDT blocks and multi-paragraph content."""

    def test_multiple_sdt_blocks(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt w:rsidR="A"><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>First</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '<w:sdt w:rsidR="B"><w:sdtPr><w:id w:val="2"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '<w:sdt><w:sdtPr><w:id w:val="3"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Third</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 3
            assert _parse_and_find_tags(path, 'sdt') == []
            tree = ET.parse(path)
            texts = [t.text for t in tree.getroot().iter(f'{{{W_NS}}}t') if t.text]
            assert texts == ['First', 'Second', 'Third']
        finally:
            os.unlink(path)

    def test_multi_paragraph_sdt_content(self):
        """sdtContent with multiple child paragraphs — all must be preserved in order."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt w:rsidR="X">'
            '<w:sdtPr><w:id w:val="10"/></w:sdtPr>'
            '<w:sdtContent>'
            '<w:p><w:r><w:t>Para 1</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Para 2</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Para 3</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            assert _parse_and_find_tags(path, 'sdt') == []
            tree = ET.parse(path)
            body = tree.getroot().find(f'{{{W_NS}}}body')
            paras = list(body)
            assert len(paras) == 3
            texts = [p.find(f'.//{{{W_NS}}}t').text for p in paras]
            assert texts == ['Para 1', 'Para 2', 'Para 3']
        finally:
            os.unlink(path)

    def test_nested_sdt(self):
        """SDT nested inside another SDT's sdtContent."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt><w:sdtPr><w:id w:val="outer"/></w:sdtPr>'
            '<w:sdtContent>'
            '<w:sdt><w:sdtPr><w:id w:val="inner"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Nested</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
            '</w:sdtContent>'
            '</w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 2
            assert _parse_and_find_tags(path, 'sdt') == []
            tree = ET.parse(path)
            texts = [t.text for t in tree.getroot().iter(f'{{{W_NS}}}t') if t.text]
            assert 'Nested' in texts
        finally:
            os.unlink(path)

    def test_sdt_preserves_surrounding_elements(self):
        """Elements before/after SDT remain intact."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:r><w:t>Before</w:t></w:r></w:p>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Middle</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '<w:p><w:r><w:t>After</w:t></w:r></w:p>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            tree = ET.parse(path)
            body = tree.getroot().find(f'{{{W_NS}}}body')
            paras = list(body)
            assert len(paras) == 3
            texts = [p.find(f'.//{{{W_NS}}}t').text for p in paras]
            assert texts == ['Before', 'Middle', 'After']
        finally:
            os.unlink(path)


class TestMalformedXML:
    """Malformed XML returns original content and logs warning."""

    def test_malformed_xml_returns_zero(self, caplog):
        xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><unclosed'
        path = _write_xml(xml)
        try:
            with caplog.at_level(logging.WARNING):
                count = unwrap_sdt(path)
            assert count == 0
            # File should be unchanged
            assert _read_xml(path) == xml
            assert any("Failed to parse XML" in r.message for r in caplog.records)
        finally:
            os.unlink(path)

    def test_malformed_xml_preserves_content(self):
        xml = '<?xml version="1.0"?><root><broken attr="no close></root>'
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 0
            assert _read_xml(path) == xml
        finally:
            os.unlink(path)


class TestEdgeCases:
    """Edge cases for SDT unwrapping."""

    def test_sdt_without_sdtcontent(self, caplog):
        """w:sdt with no w:sdtContent child is skipped with a warning."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr></w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            with caplog.at_level(logging.WARNING):
                count = unwrap_sdt(path)
            assert count == 0
            assert any("without <w:sdtContent>" in r.message for r in caplog.records)
        finally:
            os.unlink(path)

    def test_empty_sdtcontent(self):
        """SDT with empty sdtContent is still unwrapped (removed)."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent></w:sdtContent></w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            assert _parse_and_find_tags(path, 'sdt') == []
        finally:
            os.unlink(path)

    def test_sdt_with_multiple_namespaces(self):
        """Real-world document with multiple namespace declarations."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"'
            ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
            ' xmlns:o="urn:schemas-microsoft-com:office:office"'
            ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
            ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
            ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
            '<w:body>'
            '<w:sdt w:rsidR="009C6A53" w:rsidRDefault="009C6A53">'
            '<w:sdtPr>'
            '<w:rPr><w:rFonts w:ascii="Arial"/></w:rPr>'
            '<w:id w:val="1689886680"/>'
            '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj>'
            '</w:sdtPr>'
            '<w:sdtContent>'
            '<w:p w14:paraId="4B2A"><w:r><w:t>TOC Entry 1</w:t></w:r></w:p>'
            '<w:p w14:paraId="4B2B"><w:r><w:t>TOC Entry 2</w:t></w:r></w:p>'
            '</w:sdtContent>'
            '</w:sdt>'
            '</w:body>'
            '</w:document>'
        )
        path = _write_xml(xml)
        try:
            count = unwrap_sdt(path)
            assert count == 1
            assert _parse_and_find_tags(path, 'sdt') == []
            tree = ET.parse(path)
            texts = [t.text for t in tree.getroot().iter(f'{{{W_NS}}}t') if t.text]
            assert texts == ['TOC Entry 1', 'TOC Entry 2']
        finally:
            os.unlink(path)
