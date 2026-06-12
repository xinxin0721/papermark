#!/usr/bin/env python3
"""Tests for ZIP Slip protection in docx-sanitizer.

Run with:  python -m unittest test_docx_sanitizer -v
"""

import importlib.util
import os
import tempfile
import unittest
import zipfile

# ---------------------------------------------------------------------------
# Import the module whose filename contains a hyphen.
# ---------------------------------------------------------------------------
_HERE = os.path.dirname(os.path.abspath(__file__))
_spec = importlib.util.spec_from_file_location(
    "docx_sanitizer",
    os.path.join(_HERE, "docx-sanitizer.py"),
)
_mod = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_mod)
sanitize_docx = _mod.sanitize_docx

# ---------------------------------------------------------------------------
# Minimal DOCX building blocks
# ---------------------------------------------------------------------------

_CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType='
    '"application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType='
    '"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '</Types>'
)

_DOCUMENT_XML = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<w:document xmlns:w='
    '"http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>'
    '</w:document>'
)

_ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<Relationships xmlns='
    '"http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type='
    '"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"'
    ' Target="word/document.xml"/>'
    '</Relationships>'
)


def _build_docx(path, extra_entries=None):
    """Create a minimal DOCX zip at *path*.

    *extra_entries* is an optional list of ``(arcname, data)`` pairs that are
    written verbatim into the zip — useful for injecting malicious path entries.
    """
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES)
        zf.writestr("_rels/.rels", _ROOT_RELS)
        zf.writestr("word/document.xml", _DOCUMENT_XML)
        if extra_entries:
            for arcname, data in extra_entries:
                zf.writestr(arcname, data)


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------


class TestHappyPath(unittest.TestCase):
    """A well-formed minimal DOCX must sanitize successfully."""

    def setUp(self):
        self._tmpdir = tempfile.mkdtemp(prefix="docx-test-")

    def tearDown(self):
        import shutil
        shutil.rmtree(self._tmpdir, ignore_errors=True)

    def test_sanitize_normal_docx_succeeds(self):
        inp = os.path.join(self._tmpdir, "good.docx")
        out = os.path.join(self._tmpdir, "out.docx")
        _build_docx(inp)

        result = sanitize_docx(inp, out)

        self.assertTrue(result, "sanitize_docx should return True for a valid DOCX")
        self.assertTrue(os.path.isfile(out), "Output DOCX should be created")

        # The output must still be a valid zip with the expected entries.
        with zipfile.ZipFile(out, "r") as zf:
            names = zf.namelist()
            self.assertIn("word/document.xml", names)
            self.assertIn("[Content_Types].xml", names)


class TestZipSlipProtection(unittest.TestCase):
    """Verify that path-traversal and absolute-path entries are rejected."""

    # NOTE: "C:/Windows/escape.txt" is intentionally excluded.
    # On POSIX, os.path.abspath treats it as a *relative* path
    # (resolves to <tmp>/C:/Windows/escape.txt), so it stays inside the
    # temp directory and is harmless.  The startswith check only needs
    # to guard against paths that actually escape on the current OS.
    MALICIOUS_ENTRIES = [
        ("relative_dotdot",      "../escape.txt"),
        ("double_dotdot",        "../../escape.txt"),
        ("subdir_traversal",     "word/../../escape.txt"),
        ("absolute_unix_etc",    "/etc/escape.txt"),
        ("absolute_unix_root",   "/escape.txt"),
    ]

    def setUp(self):
        self._tmpdir = tempfile.mkdtemp(prefix="docx-test-")

    def tearDown(self):
        import shutil
        shutil.rmtree(self._tmpdir, ignore_errors=True)

    def _assert_no_escape_file(self, escaped_name):
        """Assert that *escaped_name* was not created in common parent dirs."""
        for directory in [
            self._tmpdir,
            os.path.dirname(self._tmpdir),
            os.path.dirname(os.path.dirname(self._tmpdir)),
            tempfile.gettempdir(),
        ]:
            candidate = os.path.join(directory, escaped_name)
            self.assertFalse(
                os.path.exists(candidate),
                f"Escaped file must not exist: {candidate}",
            )

    # -- parametrised via subTests so each arcname is reported individually ----

    def test_malicious_entries_are_rejected(self):
        for label, arcname in self.MALICIOUS_ENTRIES:
            with self.subTest(label=label, arcname=arcname):
                inp = os.path.join(self._tmpdir, f"evil_{label}.docx")
                out = os.path.join(self._tmpdir, f"out_{label}.docx")

                _build_docx(inp, extra_entries=[(arcname, b"PWNED")])

                result = sanitize_docx(inp, out)

                # 1. Must signal failure.
                self.assertFalse(
                    result,
                    f"sanitize_docx should return False for entry '{arcname}'",
                )

                # 2. No output DOCX must be produced.
                self.assertFalse(
                    os.path.exists(out),
                    "Output DOCX must not be created when a malicious entry is present",
                )

                # 3. The traversal target must not exist on disk.
                escaped_name = os.path.basename(arcname.rstrip("/"))
                self._assert_no_escape_file(escaped_name)

    def test_normal_docx_still_works_after_evil_tests(self):
        """Regression guard: happy path is unaffected by prior malicious tests."""
        inp = os.path.join(self._tmpdir, "good2.docx")
        out = os.path.join(self._tmpdir, "out2.docx")
        _build_docx(inp)

        self.assertTrue(sanitize_docx(inp, out))
        self.assertTrue(os.path.isfile(out))


if __name__ == "__main__":
    unittest.main()
