"""Tests for docx-sanitizer --dry-run functionality."""

import json
import os
import subprocess
import sys
import tempfile
import zipfile

import pytest

SCRIPT = os.path.join(os.path.dirname(__file__), "docx-sanitizer.py")

CONTENT_TYPES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '</Types>'
)

MINIMAL_DOC_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:body><w:p><w:r><w:t>Hello world</w:t></w:r></w:p></w:body>'
    '</w:document>'
)

RTL_DOC_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:body><w:p><w:pPr><w:bidi/></w:pPr>'
    '<w:r><w:rPr><w:rtl/></w:rPr><w:t>مرحبا</w:t></w:r></w:p></w:body>'
    '</w:document>'
)

SDT_DOC_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:body>'
    '<w:sdt><w:sdtPr><w:alias w:val="test"/></w:sdtPr>'
    '<w:sdtContent><w:p><w:r><w:t>inside sdt</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    '</w:body></w:document>'
)

SETTINGS_COMPAT15_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:compat><w:compatSetting '
    'w:name="compatibilityMode" '
    'w:uri="http://schemas.microsoft.com/office/word" '
    'w:val="15"/>'
    '</w:compat></w:settings>'
)

SETTINGS_NO_COMPAT_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:compat></w:compat></w:settings>'
)

HEADER_WITH_NUMPAGES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:p><w:pPr/><w:r><w:instrText> NUMPAGES </w:instrText></w:r></w:p>'
    '<w:p><w:pPr/><w:r><w:t>normal text</w:t></w:r></w:p>'
    '</w:hdr>'
)

FOOTER_CLEAN_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:p><w:pPr/><w:r><w:t>page footer</w:t></w:r></w:p>'
    '</w:ftr>'
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _make_docx(path: str, entries: dict[str, str | bytes]):
    """Create a DOCX (ZIP) with the given entries."""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries.items():
            z.writestr(name, data)


def _run(*extra_args: str, input_path: str) -> subprocess.CompletedProcess:
    """Run the sanitizer CLI."""
    cmd = [sys.executable, SCRIPT, *extra_args, input_path]
    return subprocess.run(cmd, capture_output=True, text=True, timeout=30)


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------

@pytest.fixture()
def tmp(tmp_path):
    return tmp_path


# ---------------------------------------------------------------------------
# Tests: dry-run with changes
# ---------------------------------------------------------------------------

class TestDryRunWouldModify:
    """Dry-run detects modifications that would be made."""

    def test_sdt_blocks(self, tmp):
        docx = str(tmp / "sdt.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOC_XML,
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["would_modify"] is True
        assert data["sdt_blocks_unwrapped"] == 1

    def test_glossary_removed(self, tmp):
        docx = str(tmp / "glossary.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": MINIMAL_DOC_XML,
            "word/glossary/fontTable.xml": "",
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["would_modify"] is True
        assert data["glossary_removed"] is True

    def test_rtl_compat_downgrade(self, tmp):
        docx = str(tmp / "rtl.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": RTL_DOC_XML,
            "word/settings.xml": SETTINGS_COMPAT15_XML,
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["would_modify"] is True
        assert data["rtl_detected"] is True
        assert data["compat_downgraded"] is True

    def test_numpages_fields(self, tmp):
        docx = str(tmp / "numpages.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": MINIMAL_DOC_XML,
            "word/header1.xml": HEADER_WITH_NUMPAGES_XML,
            "word/footer1.xml": FOOTER_CLEAN_XML,
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["would_modify"] is True
        assert data["numpages_fields_stripped"] == 1

    def test_all_changes_combined(self, tmp):
        """A DOCX with every fixable issue reports all flags."""
        docx = str(tmp / "all.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOC_XML.replace(
                "</w:body>", "<w:p><w:r><w:rPr><w:rtl/></w:rPr></w:p></w:body>"
            ),
            "word/settings.xml": SETTINGS_COMPAT15_XML,
            "word/glossary/fontTable.xml": "",
            "word/header1.xml": HEADER_WITH_NUMPAGES_XML,
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["would_modify"] is True
        assert data["rtl_detected"] is True
        assert data["compat_downgraded"] is True
        assert data["glossary_removed"] is True
        assert data["numpages_fields_stripped"] == 1
        assert data["sdt_blocks_unwrapped"] == 1


# ---------------------------------------------------------------------------
# Tests: dry-run with no changes
# ---------------------------------------------------------------------------

class TestDryRunNoChanges:
    """Dry-run on a clean DOCX reports no modifications."""

    def test_clean_docx(self, tmp):
        docx = str(tmp / "clean.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": MINIMAL_DOC_XML,
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["would_modify"] is False
        assert data["rtl_detected"] is False
        assert data["compat_downgraded"] is False
        assert data["glossary_removed"] is False
        assert data["numpages_fields_stripped"] == 0
        assert data["sdt_blocks_unwrapped"] == 0

    def test_rtl_but_no_compat15(self, tmp):
        """RTL content present but compat mode is not 15 — no downgrade needed."""
        docx = str(tmp / "rtl_clean.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": RTL_DOC_XML,
            "word/settings.xml": SETTINGS_NO_COMPAT_XML,
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["would_modify"] is False
        assert data["rtl_detected"] is True
        assert data["compat_downgraded"] is False

    def test_no_file_created(self, tmp):
        """Dry-run must not create any output file."""
        docx = str(tmp / "sdt.docx")
        output_path = str(tmp / "output.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOC_XML,
        })
        _run("--dry-run", input_path=docx)
        assert not os.path.exists(output_path)
        # Original input should also still be intact
        assert os.path.getsize(docx) > 0

    def test_input_unchanged(self, tmp):
        """Dry-run must not modify the input file."""
        docx = str(tmp / "sdt.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOC_XML,
        })
        original_size = os.path.getsize(docx)
        with open(docx, "rb") as f:
            original_hash = hash(f.read())
        _run("--dry-run", input_path=docx)
        assert os.path.getsize(docx) == original_size
        with open(docx, "rb") as f:
            assert hash(f.read()) == original_hash


# ---------------------------------------------------------------------------
# Tests: dry-run failure cases
# ---------------------------------------------------------------------------

class TestDryRunFailures:
    """Dry-run returns non-zero on invalid inputs."""

    def test_not_a_zip(self, tmp):
        docx = str(tmp / "bad.docx")
        with open(docx, "w") as f:
            f.write("this is not a zip file")
        result = _run("--dry-run", input_path=docx)
        assert result.returncode != 0

    def test_missing_document_xml(self, tmp):
        docx = str(tmp / "no_doc.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/styles.xml": "<styles/>",
        })
        result = _run("--dry-run", input_path=docx)
        assert result.returncode != 0

    def test_empty_file(self, tmp):
        docx = str(tmp / "empty.docx")
        with open(docx, "wb") as f:
            pass  # 0-byte file
        result = _run("--dry-run", input_path=docx)
        assert result.returncode != 0

    def test_file_not_found(self, tmp):
        result = _run("--dry-run", input_path=str(tmp / "nonexistent.docx"))
        assert result.returncode != 0

    def test_failure_no_output_created(self, tmp):
        """On failure, no output file should be created."""
        docx = str(tmp / "bad.docx")
        with open(docx, "w") as f:
            f.write("not a zip")
        output_path = str(tmp / "out.docx")
        _run("--dry-run", output_path, input_path=docx)
        assert not os.path.exists(output_path)


# ---------------------------------------------------------------------------
# Tests: --mode flag interaction with --dry-run
# ---------------------------------------------------------------------------

class TestDryRunModes:
    """Dry-run respects --mode flag."""

    def test_mode_rtl_skips_sdt(self, tmp):
        """In rtl mode, SDT blocks should not be checked."""
        docx = str(tmp / "sdt_only.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOC_XML,
        })
        result = _run("--dry-run", "--mode", "rtl", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["sdt_blocks_unwrapped"] == 0
        assert data["would_modify"] is False

    def test_mode_sdt_skips_glossary(self, tmp):
        """In sdt mode, glossary should not be checked."""
        docx = str(tmp / "glossary_only.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": MINIMAL_DOC_XML,
            "word/glossary/fontTable.xml": "",
        })
        result = _run("--dry-run", "--mode", "sdt", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["glossary_removed"] is False
        assert data["would_modify"] is False

    def test_mode_sdt_detects_sdt(self, tmp):
        docx = str(tmp / "sdt.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": SDT_DOC_XML,
        })
        result = _run("--dry-run", "--mode", "sdt", input_path=docx)
        assert result.returncode == 0
        data = json.loads(result.stdout.strip())
        assert data["sdt_blocks_unwrapped"] == 1
        assert data["would_modify"] is True


# ---------------------------------------------------------------------------
# Tests: existing --check-rtl still works
# ---------------------------------------------------------------------------

class TestCheckRtlUnchanged:
    """--check-rtl behaviour is unaffected."""

    def test_check_rtl_true(self, tmp):
        docx = str(tmp / "rtl.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": RTL_DOC_XML,
        })
        result = _run("--check-rtl", input_path=docx)
        assert result.returncode == 0
        assert result.stdout.strip() == "true"

    def test_check_rtl_false(self, tmp):
        docx = str(tmp / "clean.docx")
        _make_docx(docx, {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": MINIMAL_DOC_XML,
        })
        result = _run("--check-rtl", input_path=docx)
        assert result.returncode == 0
        assert result.stdout.strip() == "false"
