"""Tests for docx-sanitizer RTL detection and compat-mode downgrade."""

import io
import os
import subprocess
import sys
import tempfile
import zipfile

import pytest

# ---------------------------------------------------------------------------
# Import the module under test
# ---------------------------------------------------------------------------
sys.path.insert(0, os.path.dirname(__file__))
from importlib import import_module

sanitizer = import_module("docx-sanitizer")
has_rtl_content = sanitizer.has_rtl_content
downgrade_compat_mode = sanitizer.downgrade_compat_mode

SCRIPT = os.path.join(os.path.dirname(__file__), "docx-sanitizer.py")

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

MINIMAL_CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    "</Types>"
)

MINIMAL_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/>'
    "</Relationships>"
)

SETTINGS_WITH_COMPAT15 = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:compat>"
    '<w:compatSetting w:name="compatibilityMode" '
    'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>'
    "</w:compat>"
    "</w:settings>"
)


def _wrap_doc(body_xml: str) -> str:
    """Wrap a body fragment in a minimal document.xml envelope."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>" + body_xml + "</w:body>"
        "</w:document>"
    )


def _make_docx(doc_xml: str, settings_xml: str | None = None) -> bytes:
    """Build a minimal DOCX (zip) in memory and return its bytes."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", MINIMAL_CONTENT_TYPES)
        z.writestr("_rels/.rels", MINIMAL_RELS)
        z.writestr("word/document.xml", doc_xml)
        if settings_xml is not None:
            z.writestr("word/settings.xml", settings_xml)
    return buf.getvalue()


# ===================================================================
# 1. has_rtl_content — unit tests
# ===================================================================

class TestHasRtlContent:
    """has_rtl_content must detect RTL/BIDI tags in all real-world forms."""

    # ---------- positive cases (should return True) ----------

    @pytest.mark.parametrize(
        "tag",
        [
            "<w:rtl/>",                           # bare self-close
            "<w:rtl />",                          # space before />
            '<w:rtl w:val="1"/>',                  # val=1
            '<w:rtl w:val="1" />',                # val=1, space
            '<w:rtl w:val="true"/>',               # val=true
            '<w:rtl w:val="True"/>',               # val=True (case)
            "<w:rtl></w:rtl>",                     # non-self-closing, no val
            "<w:rtl w:val='1'/>",                  # single quotes
        ],
    )
    def test_rtl_positive(self, tag):
        assert has_rtl_content(_wrap_doc(f"<w:rPr>{tag}</w:rPr>"))

    @pytest.mark.parametrize(
        "tag",
        [
            "<w:bidi/>",
            "<w:bidi />",
            '<w:bidi w:val="1"/>',
            '<w:bidi w:val="1" />',
            '<w:bidi w:val="true"/>',
            "<w:bidi></w:bidi>",
        ],
    )
    def test_bidi_positive(self, tag):
        assert has_rtl_content(_wrap_doc(f"<w:pPr>{tag}</w:pPr>"))

    # ---------- negative cases (should return False) ----------

    @pytest.mark.parametrize(
        "tag",
        [
            '<w:rtl w:val="0"/>',
            '<w:rtl w:val="0" />',
            '<w:rtl w:val="false"/>',
            '<w:rtl w:val="False"/>',
            '<w:bidi w:val="0"/>',
            '<w:bidi w:val="false"/>',
        ],
    )
    def test_explicit_off(self, tag):
        assert not has_rtl_content(_wrap_doc(f"<w:rPr>{tag}</w:rPr>"))

    def test_no_rtl_at_all(self):
        assert not has_rtl_content(_wrap_doc("<w:r><w:t>hello</w:t></w:r>"))

    def test_mixed_on_and_off(self):
        """If at least one tag is on, result should be True."""
        xml = _wrap_doc(
            '<w:rPr><w:rtl w:val="0"/></w:rPr>'
            '<w:rPr><w:bidi w:val="1"/></w:rPr>'
        )
        assert has_rtl_content(xml)


# ===================================================================
# 2. --check-rtl CLI stdout tests
# ===================================================================

class TestCheckRtlCli:
    """Running the script with --check-rtl should print 'true' or 'false'."""

    def _run_check_rtl(self, docx_bytes: bytes) -> str:
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as f:
            f.write(docx_bytes)
            f.flush()
            tmp = f.name
        try:
            result = subprocess.run(
                [sys.executable, SCRIPT, "--check-rtl", tmp],
                capture_output=True,
                text=True,
                timeout=10,
            )
            assert result.returncode == 0, result.stderr
            return result.stdout.strip()
        finally:
            os.unlink(tmp)

    def test_stdout_true_simple(self):
        doc = _wrap_doc("<w:rPr><w:rtl/></w:rPr>")
        assert self._run_check_rtl(_make_docx(doc)) == "true"

    def test_stdout_true_val1(self):
        doc = _wrap_doc('<w:rPr><w:rtl w:val="1"/></w:rPr>')
        assert self._run_check_rtl(_make_docx(doc)) == "true"

    def test_stdout_true_bidi_val1(self):
        doc = _wrap_doc('<w:pPr><w:bidi w:val="1" /></w:pPr>')
        assert self._run_check_rtl(_make_docx(doc)) == "true"

    def test_stdout_false_val0(self):
        doc = _wrap_doc('<w:rPr><w:rtl w:val="0"/></w:rPr>')
        assert self._run_check_rtl(_make_docx(doc)) == "false"

    def test_stdout_false_no_rtl(self):
        doc = _wrap_doc("<w:r><w:t>plain</w:t></w:r>")
        assert self._run_check_rtl(_make_docx(doc)) == "false"


# ===================================================================
# 3. sanitize mode=rtl: settings.xml compat 15 → 14
# ===================================================================

class TestSanitizeCompatDowngrade:
    """mode=rtl must downgrade compatibilityMode 15→14 when RTL is present."""

    def test_compat15_to_14(self):
        doc = _wrap_doc('<w:rPr><w:rtl w:val="1"/></w:rPr>')
        docx_bytes = _make_docx(doc, settings_xml=SETTINGS_WITH_COMPAT15)

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as fi:
            fi.write(docx_bytes)
            fi.flush()
            input_path = fi.name

        output_path = input_path + ".out.docx"
        try:
            ok = sanitizer.sanitize_docx(input_path, output_path, mode="rtl")
            assert ok, "sanitize_docx returned False"

            with zipfile.ZipFile(output_path, "r") as z:
                settings = z.read("word/settings.xml").decode("utf-8")
            assert 'w:val="14"' in settings
            assert 'w:val="15"' not in settings
        finally:
            os.unlink(input_path)
            if os.path.exists(output_path):
                os.unlink(output_path)

    def test_compat_no_downgrade_when_no_rtl(self):
        """Without RTL content, compatibilityMode must stay at 15."""
        doc = _wrap_doc("<w:r><w:t>plain</w:t></w:r>")
        docx_bytes = _make_docx(doc, settings_xml=SETTINGS_WITH_COMPAT15)

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as fi:
            fi.write(docx_bytes)
            fi.flush()
            input_path = fi.name

        output_path = input_path + ".out.docx"
        try:
            ok = sanitizer.sanitize_docx(input_path, output_path, mode="rtl")
            assert ok

            with zipfile.ZipFile(output_path, "r") as z:
                settings = z.read("word/settings.xml").decode("utf-8")
            assert 'w:val="15"' in settings
        finally:
            os.unlink(input_path)
            if os.path.exists(output_path):
                os.unlink(output_path)

    def test_compat_downgrade_with_attributed_bidi(self):
        """Real-world case: <w:bidi w:val="1" /> must trigger downgrade."""
        doc = _wrap_doc('<w:pPr><w:bidi w:val="1" /></w:pPr>')
        docx_bytes = _make_docx(doc, settings_xml=SETTINGS_WITH_COMPAT15)

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as fi:
            fi.write(docx_bytes)
            fi.flush()
            input_path = fi.name

        output_path = input_path + ".out.docx"
        try:
            ok = sanitizer.sanitize_docx(input_path, output_path, mode="rtl")
            assert ok

            with zipfile.ZipFile(output_path, "r") as z:
                settings = z.read("word/settings.xml").decode("utf-8")
            assert 'w:val="14"' in settings
            assert 'w:val="15"' not in settings
        finally:
            os.unlink(input_path)
            if os.path.exists(output_path):
                os.unlink(output_path)
