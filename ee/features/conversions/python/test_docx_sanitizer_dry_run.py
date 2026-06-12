"""Tests for docx-sanitizer.py --dry-run."""

import io
import json
import os
import subprocess
import sys
import tempfile
import zipfile

import pytest

SCRIPT = os.path.join(os.path.dirname(__file__), "docx-sanitizer.py")

CONTENT_TYPES_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""

CLEAN_DOCUMENT_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>
</w:document>"""

SDT_DOCUMENT_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>A</w:t></w:r></w:p></w:sdtContent></w:sdt>
    <w:sdt><w:sdtPr><w:id w:val="2"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>B</w:t></w:r></w:p></w:sdtContent></w:sdt>
  </w:body>
</w:document>"""

RTL_DOCUMENT_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>مرحبا</w:t></w:r></w:p></w:body>
</w:document>"""

SETTINGS_COMPAT15_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:compat>
    <w:compatSetting w:name="compatibilityMode"
      w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
</w:settings>"""

HEADER_NUMPAGES_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText> IF </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText> NUMPAGES </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:instrText> &gt; 1 "Page X" "" </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:p>
</w:hdr>"""


def _build_docx(files: dict[str, str]) -> bytes:
    """Build a minimal DOCX (ZIP) in memory from a dict of {arcname: content}."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in files.items():
            zf.writestr(name, content)
    return buf.getvalue()


def _run_dry_run(docx_bytes: bytes, extra_args: list[str] | None = None) -> subprocess.CompletedProcess:
    """Write docx_bytes to a temp file and run --dry-run, returning the result."""
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as f:
        f.write(docx_bytes)
        path = f.name
    try:
        cmd = [sys.executable, SCRIPT, "--dry-run"] + (extra_args or []) + [path]
        return subprocess.run(cmd, capture_output=True, text=True)
    finally:
        os.unlink(path)


# ---------- no modifications ----------

class TestDryRunNoChanges:
    """A clean DOCX should report would_modify=false and all counters zero."""

    def test_clean_document(self):
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": CLEAN_DOCUMENT_XML,
        })
        result = _run_dry_run(data)
        assert result.returncode == 0
        stats = json.loads(result.stdout)
        assert stats["would_modify"] is False
        assert stats["rtl_detected"] is False
        assert stats["compat_downgraded"] is False
        assert stats["glossary_removed"] is False
        assert stats["numpages_fields_stripped"] == 0
        assert stats["sdt_blocks_unwrapped"] == 0


# ---------- modifications detected ----------

class TestDryRunWithChanges:
    """Documents that need sanitization should report would_modify=true."""

    def test_sdt_blocks(self):
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOCUMENT_XML,
        })
        result = _run_dry_run(data)
        assert result.returncode == 0
        stats = json.loads(result.stdout)
        assert stats["would_modify"] is True
        assert stats["sdt_blocks_unwrapped"] == 2

    def test_rtl_with_compat15(self):
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": RTL_DOCUMENT_XML,
            "word/settings.xml": SETTINGS_COMPAT15_XML,
        })
        result = _run_dry_run(data)
        assert result.returncode == 0
        stats = json.loads(result.stdout)
        assert stats["would_modify"] is True
        assert stats["rtl_detected"] is True
        assert stats["compat_downgraded"] is True

    def test_glossary(self):
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": CLEAN_DOCUMENT_XML,
            "word/glossary/document.xml": CLEAN_DOCUMENT_XML,
        })
        result = _run_dry_run(data)
        assert result.returncode == 0
        stats = json.loads(result.stdout)
        assert stats["would_modify"] is True
        assert stats["glossary_removed"] is True

    def test_numpages_fields(self):
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": CLEAN_DOCUMENT_XML,
            "word/header1.xml": HEADER_NUMPAGES_XML,
        })
        result = _run_dry_run(data)
        assert result.returncode == 0
        stats = json.loads(result.stdout)
        assert stats["would_modify"] is True
        assert stats["numpages_fields_stripped"] == 1

    def test_all_issues_combined(self):
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOCUMENT_XML.replace(
                "<w:body>",
                "<w:body><w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>X</w:t></w:r></w:p>",
            ),
            "word/settings.xml": SETTINGS_COMPAT15_XML,
            "word/glossary/document.xml": CLEAN_DOCUMENT_XML,
            "word/header1.xml": HEADER_NUMPAGES_XML,
        })
        result = _run_dry_run(data)
        assert result.returncode == 0
        stats = json.loads(result.stdout)
        assert stats["would_modify"] is True
        assert stats["rtl_detected"] is True
        assert stats["compat_downgraded"] is True
        assert stats["glossary_removed"] is True
        assert stats["numpages_fields_stripped"] == 1
        assert stats["sdt_blocks_unwrapped"] == 2

    def test_mode_rtl_skips_sdt(self):
        """--mode rtl should not report sdt_blocks_unwrapped."""
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOCUMENT_XML,
        })
        result = _run_dry_run(data, extra_args=["--mode", "rtl"])
        assert result.returncode == 0
        stats = json.loads(result.stdout)
        assert stats["sdt_blocks_unwrapped"] == 0

    def test_no_output_file_created(self, tmp_path):
        """--dry-run must never create an output file."""
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOCUMENT_XML,
        })
        input_file = tmp_path / "input.docx"
        output_file = tmp_path / "output.docx"
        input_file.write_bytes(data)
        cmd = [sys.executable, SCRIPT, "--dry-run", str(input_file), str(output_file)]
        result = subprocess.run(cmd, capture_output=True, text=True)
        assert result.returncode == 0
        assert not output_file.exists()


# ---------- failure inputs ----------

class TestDryRunFailures:
    """Bad inputs must cause non-zero exit and produce no output file."""

    def test_bad_zip(self):
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as f:
            f.write(b"this is not a zip file at all")
            path = f.name
        try:
            cmd = [sys.executable, SCRIPT, "--dry-run", path]
            result = subprocess.run(cmd, capture_output=True, text=True)
            assert result.returncode != 0
        finally:
            os.unlink(path)

    def test_missing_document_xml(self):
        data = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            # no word/document.xml
        })
        result = _run_dry_run(data)
        assert result.returncode != 0

    def test_missing_input_file(self):
        cmd = [sys.executable, SCRIPT, "--dry-run", "/nonexistent/file.docx"]
        result = subprocess.run(cmd, capture_output=True, text=True)
        assert result.returncode != 0
