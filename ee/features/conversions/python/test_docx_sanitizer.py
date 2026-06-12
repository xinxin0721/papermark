#!/usr/bin/env python3
"""Tests for docx-sanitizer.py — RTL detection and compatibilityMode downgrade."""

import importlib.util
import io
import os
import subprocess
import sys
import textwrap
import tempfile
import zipfile

import pytest

# ---------------------------------------------------------------------------
# Import the module (filename has a hyphen, so we use importlib)
# ---------------------------------------------------------------------------
_MODULE_PATH = os.path.join(os.path.dirname(__file__), "docx-sanitizer.py")
_spec = importlib.util.spec_from_file_location("docx_sanitizer", _MODULE_PATH)
sanitizer = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(sanitizer)

has_rtl_content = sanitizer.has_rtl_content
downgrade_compat_mode = sanitizer.downgrade_compat_mode
sanitize_docx = sanitizer.sanitize_docx
check_rtl = sanitizer.check_rtl


# ---------------------------------------------------------------------------
# Helpers — build minimal DOCX (ZIP) in memory
# ---------------------------------------------------------------------------

_SETTINGS_XML_COMPAT15 = textwrap.dedent("""\
    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:compat>
        <w:compatSetting w:name="compatibilityMode"
                         w:uri="http://schemas.microsoft.com/office/word"
                         w:val="15"/>
      </w:compat>
    </w:settings>
""")

_SETTINGS_XML_COMPAT14 = textwrap.dedent("""\
    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:compat>
        <w:compatSetting w:name="compatibilityMode"
                         w:uri="http://schemas.microsoft.com/office/word"
                         w:val="14"/>
      </w:compat>
    </w:settings>
""")

_CONTENT_TYPES = textwrap.dedent("""\
    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml"
                ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/settings.xml"
                ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
    </Types>
""")


def _make_docx(document_xml: str, settings_xml: str | None = None) -> str:
    """Create a temporary .docx file and return its path."""
    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES)
        zf.writestr("word/document.xml", document_xml)
        if settings_xml is not None:
            zf.writestr("word/settings.xml", settings_xml)
    return path


def _read_settings_from_docx(path: str) -> str:
    with zipfile.ZipFile(path, "r") as zf:
        return zf.read("word/settings.xml").decode("utf-8")


# ===========================================================================
# 1. has_rtl_content — unit tests
# ===========================================================================

class TestHasRtlContent:
    """Exhaustive coverage for every RTL / BIDI tag variant."""

    # --- positive cases (should return True) ---

    def test_bare_self_closing_rtl(self):
        assert has_rtl_content("<w:rtl/>") is True

    def test_bare_self_closing_bidi(self):
        assert has_rtl_content("<w:bidi/>") is True

    def test_self_closing_with_space_before_slash(self):
        assert has_rtl_content("<w:rtl />") is True

    def test_val_1_rtl(self):
        assert has_rtl_content('<w:rtl w:val="1"/>') is True

    def test_val_1_bidi(self):
        assert has_rtl_content('<w:bidi w:val="1"/>') is True

    def test_val_true_rtl(self):
        assert has_rtl_content('<w:rtl w:val="true"/>') is True

    def test_val_true_bidi(self):
        assert has_rtl_content('<w:bidi w:val="true"/>') is True

    def test_val_1_with_space(self):
        """Common Word output: space before the closing slash."""
        assert has_rtl_content('<w:rtl w:val="1" />') is True

    def test_val_1_bidi_with_space(self):
        assert has_rtl_content('<w:bidi w:val="1" />') is True

    def test_extra_attributes(self):
        """Tag may carry additional attributes alongside w:val."""
        assert has_rtl_content(
            '<w:rtl w:val="1" w14:paraId="ABC" />'
        ) is True

    def test_paired_empty_rtl(self):
        assert has_rtl_content("<w:rtl></w:rtl>") is True

    def test_paired_empty_bidi(self):
        assert has_rtl_content("<w:bidi></w:bidi>") is True

    def test_paired_with_val_1(self):
        assert has_rtl_content('<w:rtl w:val="1"></w:rtl>') is True

    def test_embedded_in_paragraph(self):
        """Realistic snippet inside a <w:pPr> block."""
        xml = (
            '<w:pPr>'
            '<w:bidi w:val="1"/>'
            '<w:rtl w:val="1"/>'
            '</w:pPr>'
        )
        assert has_rtl_content(xml) is True

    def test_full_document_xml(self):
        xml = textwrap.dedent("""\
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:body>
                <w:p>
                  <w:pPr>
                    <w:rtl w:val="1"/>
                  </w:pPr>
                  <w:r><w:t>مرحبا</w:t></w:r>
                </w:p>
              </w:body>
            </w:document>
        """)
        assert has_rtl_content(xml) is True

    # --- negative cases (should return False) ---

    def test_no_rtl_at_all(self):
        assert has_rtl_content("<w:pPr><w:jc w:val=\"center\"/></w:pPr>") is False

    def test_empty_string(self):
        assert has_rtl_content("") is False

    def test_val_0_rtl(self):
        assert has_rtl_content('<w:rtl w:val="0"/>') is False

    def test_val_0_bidi(self):
        assert has_rtl_content('<w:bidi w:val="0"/>') is False

    def test_val_false_rtl(self):
        assert has_rtl_content('<w:rtl w:val="false"/>') is False

    def test_val_false_bidi(self):
        assert has_rtl_content('<w:bidi w:val="false"/>') is False

    def test_val_0_with_space(self):
        assert has_rtl_content('<w:rtl w:val="0" />') is False

    def test_val_false_paired(self):
        assert has_rtl_content('<w:rtl w:val="false"></w:rtl>') is False

    def test_only_val_0_among_real_content(self):
        """If every RTL tag is disabled, result must be False."""
        xml = (
            '<w:pPr>'
            '<w:rtl w:val="0"/>'
            '<w:bidi w:val="false"/>'
            '</w:pPr>'
        )
        assert has_rtl_content(xml) is False

    def test_similar_tag_name_not_matched(self):
        """<w:rtlGutter> or other tags starting with 'rtl' must not match."""
        assert has_rtl_content('<w:rtlGutter w:val="1"/>') is False


# ===========================================================================
# 2. downgrade_compat_mode — unit tests
# ===========================================================================

class TestDowngradeCompatMode:

    def test_downgrades_15_to_14(self):
        result, changed = downgrade_compat_mode(_SETTINGS_XML_COMPAT15)
        assert changed is True
        assert 'w:val="14"' in result
        assert 'w:val="15"' not in result

    def test_no_change_when_already_14(self):
        result, changed = downgrade_compat_mode(_SETTINGS_XML_COMPAT14)
        assert changed is False
        assert 'w:val="14"' in result

    def test_no_change_when_no_compat_setting(self):
        xml = '<w:settings xmlns:w="..."></w:settings>'
        result, changed = downgrade_compat_mode(xml)
        assert changed is False


# ===========================================================================
# 3. check_rtl — CLI stdout integration tests
# ===========================================================================

class TestCheckRtlCli:
    """Run the script with --check-rtl and verify stdout is 'true' / 'false'."""

    def _run_check_rtl(self, docx_path: str) -> str:
        result = subprocess.run(
            [sys.executable, _MODULE_PATH, "--check-rtl", docx_path],
            capture_output=True, text=True,
        )
        assert result.returncode == 0, result.stderr
        return result.stdout.strip()

    def test_check_rtl_true_with_attributed_tag(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl w:val="1"/></w:pPr></w:p></w:body></w:document>'
        path = _make_docx(doc_xml)
        try:
            assert self._run_check_rtl(path) == "true"
        finally:
            os.unlink(path)

    def test_check_rtl_true_with_bidi_val_1_space(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:bidi w:val="1" /></w:pPr></w:p></w:body></w:document>'
        path = _make_docx(doc_xml)
        try:
            assert self._run_check_rtl(path) == "true"
        finally:
            os.unlink(path)

    def test_check_rtl_false_no_rtl(self):
        doc_xml = '<w:document><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>'
        path = _make_docx(doc_xml)
        try:
            assert self._run_check_rtl(path) == "false"
        finally:
            os.unlink(path)

    def test_check_rtl_false_val_0(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl w:val="0"/></w:pPr></w:p></w:body></w:document>'
        path = _make_docx(doc_xml)
        try:
            assert self._run_check_rtl(path) == "false"
        finally:
            os.unlink(path)

    def test_check_rtl_false_val_false(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:bidi w:val="false"/></w:pPr></w:p></w:body></w:document>'
        path = _make_docx(doc_xml)
        try:
            assert self._run_check_rtl(path) == "false"
        finally:
            os.unlink(path)

    def test_check_rtl_true_bare_tag(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl/></w:pPr></w:p></w:body></w:document>'
        path = _make_docx(doc_xml)
        try:
            assert self._run_check_rtl(path) == "true"
        finally:
            os.unlink(path)


# ===========================================================================
# 4. sanitize_docx — end-to-end: RTL detection triggers compat 15 → 14
# ===========================================================================

class TestSanitizeRtlCompatDowngrade:
    """Verify that sanitize_docx downgrades settings.xml when RTL is detected."""

    def _sanitize_and_read_settings(self, doc_xml: str, settings_xml: str,
                                    mode: str = "rtl") -> str:
        in_path = _make_docx(doc_xml, settings_xml)
        out_fd, out_path = tempfile.mkstemp(suffix=".docx")
        os.close(out_fd)
        try:
            ok = sanitize_docx(in_path, out_path, mode=mode)
            assert ok is True
            return _read_settings_from_docx(out_path)
        finally:
            os.unlink(in_path)
            if os.path.exists(out_path):
                os.unlink(out_path)

    def test_rtl_val_1_triggers_downgrade(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl w:val="1"/></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15)
        assert 'w:val="14"' in result
        assert 'w:val="15"' not in result

    def test_bidi_val_1_with_space_triggers_downgrade(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:bidi w:val="1" /></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15)
        assert 'w:val="14"' in result
        assert 'w:val="15"' not in result

    def test_rtl_val_true_triggers_downgrade(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl w:val="true"/></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15)
        assert 'w:val="14"' in result

    def test_bare_rtl_triggers_downgrade(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl/></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15)
        assert 'w:val="14"' in result

    def test_no_rtl_skips_downgrade(self):
        doc_xml = '<w:document><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15)
        assert 'w:val="15"' in result  # unchanged

    def test_rtl_val_0_skips_downgrade(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl w:val="0"/></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15)
        assert 'w:val="15"' in result  # unchanged — val=0 means no RTL

    def test_rtl_val_false_skips_downgrade(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:bidi w:val="false"/></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15)
        assert 'w:val="15"' in result  # unchanged

    def test_mode_all_also_downgrades(self):
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl w:val="1"/></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15, mode="all")
        assert 'w:val="14"' in result

    def test_mode_sdt_does_not_downgrade(self):
        """mode=sdt should skip the RTL compat path entirely."""
        doc_xml = '<w:document><w:body><w:p><w:pPr><w:rtl w:val="1"/></w:pPr></w:p></w:body></w:document>'
        result = self._sanitize_and_read_settings(doc_xml, _SETTINGS_XML_COMPAT15, mode="sdt")
        assert 'w:val="15"' in result  # unchanged — sdt mode skips RTL
