"""Tests for ZIP Slip protection in docx-sanitizer.py."""

import io
import os
import tempfile
import zipfile

import pytest

# Import the sanitizer from the same directory
import sys
sys.path.insert(0, os.path.dirname(__file__))
from importlib import import_module

# Module has a hyphen in name, use importlib
sanitizer = import_module("docx-sanitizer")
sanitize_docx = sanitizer.sanitize_docx

# Minimal valid DOCX content
MINIMAL_DOCUMENT_XML = b"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>
</w:document>
"""

MINIMAL_CONTENT_TYPES_XML = b"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""

MINIMAL_RELS_XML = b"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""


def _make_minimal_docx(buf: io.BytesIO):
    """Write a minimal valid DOCX structure into buf."""
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", MINIMAL_CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", MINIMAL_RELS_XML)
        zf.writestr("word/document.xml", MINIMAL_DOCUMENT_XML)


def _make_malicious_docx(buf: io.BytesIO, evil_entry_name: str):
    """Write a DOCX zip that contains a normal document.xml plus a path-traversal entry."""
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", MINIMAL_CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", MINIMAL_RELS_XML)
        zf.writestr("word/document.xml", MINIMAL_DOCUMENT_XML)
        zf.writestr(evil_entry_name, b"EVIL PAYLOAD")


class TestZipSlipProtection:
    """Verify that ZIP Slip attacks are blocked by sanitize_docx()."""

    def test_relative_path_traversal_blocked(self, tmp_path):
        """A zip entry with ../escape.txt must not escape the temp directory."""
        # Build malicious docx
        malicious_buf = io.BytesIO()
        _make_malicious_docx(malicious_buf, "../escape.txt")
        input_file = tmp_path / "malicious_relative.docx"
        input_file.write_bytes(malicious_buf.getvalue())

        output_file = tmp_path / "output.docx"

        # The escape target would land in tmp_path's parent
        escape_target = tmp_path.parent / "escape.txt"

        result = sanitize_docx(str(input_file), str(output_file))

        assert result is False, "sanitize_docx should return False for path-traversal zip"
        assert not escape_target.exists(), "File must not be written outside temp directory"
        assert not output_file.exists(), "No output docx should be produced on failure"

    def test_deep_relative_path_traversal_blocked(self, tmp_path):
        """A zip entry with ../../deep_escape.txt must be rejected."""
        malicious_buf = io.BytesIO()
        _make_malicious_docx(malicious_buf, "word/../../deep_escape.txt")
        input_file = tmp_path / "malicious_deep.docx"
        input_file.write_bytes(malicious_buf.getvalue())

        output_file = tmp_path / "output.docx"
        escape_target = tmp_path.parent / "deep_escape.txt"

        result = sanitize_docx(str(input_file), str(output_file))

        assert result is False
        assert not escape_target.exists()
        assert not output_file.exists()

    def test_absolute_path_entry_blocked(self, tmp_path):
        """A zip entry with an absolute path must be rejected."""
        # Use a temp file path as the absolute entry target
        abs_target = os.path.join(tempfile.gettempdir(), "zipslip_abs_test_evil.txt")

        malicious_buf = io.BytesIO()
        _make_malicious_docx(malicious_buf, abs_target)
        input_file = tmp_path / "malicious_absolute.docx"
        input_file.write_bytes(malicious_buf.getvalue())

        output_file = tmp_path / "output.docx"

        result = sanitize_docx(str(input_file), str(output_file))

        assert result is False, "sanitize_docx should return False for absolute-path zip entry"
        assert not os.path.exists(abs_target), "File must not be created at absolute path"
        assert not output_file.exists(), "No output docx should be produced on failure"

    def test_normal_minimal_docx_succeeds(self, tmp_path):
        """A normal minimal DOCX must sanitize successfully."""
        buf = io.BytesIO()
        _make_minimal_docx(buf)
        input_file = tmp_path / "normal.docx"
        input_file.write_bytes(buf.getvalue())

        output_file = tmp_path / "output.docx"

        result = sanitize_docx(str(input_file), str(output_file))

        assert result is True, "sanitize_docx should succeed for a valid minimal DOCX"
        assert output_file.exists(), "Output docx must be created"
        # Verify the output is a valid zip
        assert zipfile.is_zipfile(str(output_file))
        with zipfile.ZipFile(str(output_file), "r") as zf:
            assert "word/document.xml" in zf.namelist()


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
