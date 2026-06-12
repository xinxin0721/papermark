"""Tests for unwrap_sdt() and sanitize_docx(mode='sdt')."""

import importlib
import os
import tempfile
import zipfile

import pytest

# The module file uses a hyphen in its name, so we load it via importlib.
_mod_path = os.path.join(os.path.dirname(__file__), "docx-sanitizer.py")
_spec = importlib.util.spec_from_file_location("docx_sanitizer", _mod_path)
sanitizer = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(sanitizer)

unwrap_sdt = sanitizer.unwrap_sdt
sanitize_docx = sanitizer.sanitize_docx


# ---------------------------------------------------------------------------
# unwrap_sdt() unit tests
# ---------------------------------------------------------------------------

class TestUnwrapSdtSingle:
    """Single <w:sdt> block should be replaced by its sdtContent inner XML."""

    def test_single_sdt_unwrapped(self):
        xml = (
            '<w:body>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
            '</w:body>'
        )
        result, count = unwrap_sdt(xml)
        assert count == 1
        assert '<w:sdt>' not in result
        assert '<w:p><w:r><w:t>Hello</w:t></w:r></w:p>' in result
        assert result.startswith('<w:body>') and result.endswith('</w:body>')


class TestUnwrapSdtMultiple:
    """Consecutive <w:sdt> blocks should all be unwrapped."""

    def test_two_consecutive_sdts(self):
        sdt_block = (
            '<w:sdt><w:sdtPr><w:id w:val="{id}"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Para{id}</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
        )
        xml = '<w:body>' + sdt_block.format(id=1) + sdt_block.format(id=2) + '</w:body>'
        result, count = unwrap_sdt(xml)
        assert count == 2
        assert '<w:sdt>' not in result
        assert 'Para1' in result
        assert 'Para2' in result

    def test_three_consecutive_sdts(self):
        blocks = ''.join(
            f'<w:sdt><w:sdtPr><w:id w:val="{i}"/></w:sdtPr>'
            f'<w:sdtContent><w:p><w:r><w:t>T{i}</w:t></w:r></w:p></w:sdtContent>'
            f'</w:sdt>'
            for i in range(3)
        )
        xml = '<w:body>' + blocks + '</w:body>'
        result, count = unwrap_sdt(xml)
        assert count == 3
        assert '<w:sdt>' not in result
        for i in range(3):
            assert f'T{i}' in result


class TestUnwrapSdtIncomplete:
    """SDT blocks without <w:sdtContent> should stay untouched, count=0."""

    def test_sdt_without_sdtcontent(self):
        xml = (
            '<w:body>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr></w:sdt>'
            '</w:body>'
        )
        result, count = unwrap_sdt(xml)
        assert count == 0
        assert result == xml

    def test_sdt_missing_closing_sdtcontent(self):
        xml = (
            '<w:body>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent><w:p/>'
            '</w:sdt>'
            '</w:body>'
        )
        result, count = unwrap_sdt(xml)
        assert count == 0
        assert result == xml


class TestUnwrapSdtPreservesOrder:
    """Paragraphs outside SDT blocks must keep their original order."""

    def test_paragraph_order_preserved(self):
        xml = (
            '<w:body>'
            '<w:p><w:r><w:t>First</w:t></w:r></w:p>'
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
            '<w:p><w:r><w:t>Third</w:t></w:r></w:p>'
        )
        result, count = unwrap_sdt(xml)
        assert count == 1
        first = result.index('First')
        second = result.index('Second')
        third = result.index('Third')
        assert first < second < third

    def test_no_sdt_passthrough(self):
        xml = '<w:body><w:p><w:r><w:t>A</w:t></w:r></w:p></w:body>'
        result, count = unwrap_sdt(xml)
        assert count == 0
        assert result == xml


# ---------------------------------------------------------------------------
# sanitize_docx(mode="sdt") integration test
# ---------------------------------------------------------------------------

# Minimal document.xml wrapper
_DOC_XML_TEMPLATE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:body>{body}</w:body>'
    '</w:document>'
)

_CONTENT_TYPES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '</Types>'
)

_RELS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/>'
    '</Relationships>'
)


def _make_minimal_docx(path: str, body_xml: str):
    """Create a minimal .docx with the given body XML inside <w:body>."""
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', _CONTENT_TYPES_XML)
        z.writestr('_rels/.rels', _RELS_XML)
        z.writestr('word/document.xml', _DOC_XML_TEMPLATE.format(body=body_xml))


class TestSanitizeDocxSdtMode:
    """sanitize_docx(mode='sdt') should unwrap SDTs and write back."""

    def test_sdt_unwrapped_in_output_docx(self, tmp_path):
        body = (
            '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>Content</w:t></w:r></w:p></w:sdtContent>'
            '</w:sdt>'
        )
        src = str(tmp_path / 'input.docx')
        dst = str(tmp_path / 'output.docx')
        _make_minimal_docx(src, body)

        result = sanitize_docx(src, dst, mode='sdt')
        assert result is True

        with zipfile.ZipFile(dst, 'r') as z:
            doc = z.read('word/document.xml').decode('utf-8')

        assert '<w:sdt>' not in doc
        assert '<w:t>Content</w:t>' in doc

    def test_no_sdt_passthrough(self, tmp_path):
        body = '<w:p><w:r><w:t>Plain</w:t></w:r></w:p>'
        src = str(tmp_path / 'input.docx')
        dst = str(tmp_path / 'output.docx')
        _make_minimal_docx(src, body)

        result = sanitize_docx(src, dst, mode='sdt')
        assert result is True

        with zipfile.ZipFile(dst, 'r') as z:
            doc = z.read('word/document.xml').decode('utf-8')

        assert '<w:t>Plain</w:t>' in doc
