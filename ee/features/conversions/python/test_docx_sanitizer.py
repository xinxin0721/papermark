"""
Regression tests for strip_numpages_fields_in_hf via sanitize_docx(mode="all").

Builds minimal DOCX (ZIP) files in-memory, runs the full sanitize pipeline,
and verifies that:

1. NUMPAGES / SECTIONPAGES field paragraphs in headers/footers are replaced
   with empty paragraphs that preserve the original <w:pPr>.
2. Identical field text in word/document.xml is left untouched.
3. When no NUMPAGES fields are present, the output zip entries are
   byte-identical to the input (no spurious rewrites).
"""

import io
import os
import zipfile
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

# ---------------------------------------------------------------------------
# Make the sanitizer module importable regardless of CWD.
# ---------------------------------------------------------------------------
_SANITIZER_DIR = Path(__file__).resolve().parent
import sys
if str(_SANITIZER_DIR) not in sys.path:
    sys.path.insert(0, str(_SANITIZER_DIR))

from importlib import import_module as _import
sanitizer = _import("docx-sanitizer")
sanitize_docx = sanitizer.sanitize_docx

# ---------------------------------------------------------------------------
# XML fragments
# ---------------------------------------------------------------------------
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

CONTENT_TYPES_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>"""

# Plain body paragraph — no field codes, no RTL, no SDT.
DOCUMENT_XML = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
            xmlns:w="{W}">
  <w:body>
    <w:p>
      <w:r><w:t>Hello world</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r>
        <w:instrText xml:space="preserve"> NUMPAGES </w:instrText>
      </w:r>
    </w:p>
  </w:body>
</w:document>"""


def _make_header_with_numpages() -> str:
    """Header XML: one normal paragraph + one NUMPAGES paragraph with pPr."""
    return f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W}"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p>
    <w:pPr><w:jc w:val="right"/></w:pPr>
    <w:r><w:t>Normal header text</w:t></w:r>
  </w:p>
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r>
      <w:fldChar w:fldCharType="begin"/>
    </w:r>
    <w:r>
      <w:instrText xml:space="preserve"> NUMPAGES </w:instrText>
    </w:r>
    <w:r>
      <w:fldChar w:fldCharType="end"/>
    </w:r>
  </w:p>
</w:hdr>"""


def _make_footer_with_sectionpages() -> str:
    """Footer XML: one SECTIONPAGES paragraph without an explicit pPr."""
    return f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W}"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p>
    <w:r>
      <w:fldChar w:fldCharType="begin"/>
    </w:r>
    <w:r>
      <w:instrText xml:space="preserve"> SECTIONPAGES </w:instrText>
    </w:r>
    <w:r>
      <w:fldChar w:fldCharType="end"/>
    </w:r>
  </w:p>
</w:ftr>"""


def _make_plain_header() -> str:
    return f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W}"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p>
    <w:pPr><w:jc w:val="left"/></w:pPr>
    <w:r><w:t>Plain header</w:t></w:r>
  </w:p>
</w:hdr>"""


def _make_plain_footer() -> str:
    return f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W}"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p>
    <w:r><w:t>Plain footer</w:t></w:r>
  </w:p>
</w:ftr>"""


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _build_docx(files: dict[str, str | bytes]) -> bytes:
    """Create a ZIP (DOCX) in memory from a {arcname: content} mapping."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for arcname, content in files.items():
            if isinstance(content, str):
                content = content.encode("utf-8")
            zf.writestr(arcname, content)
    return buf.getvalue()


def _read_zip_entry(data: bytes, name: str) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return zf.read(name)


def _parse_xml(data: bytes) -> ET.Element:
    return ET.fromstring(data)


def _ns(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _get_p_texts(p_elem: ET.Element) -> list[str]:
    """Collect all <w:instrText> and <w:t> text inside a paragraph."""
    texts: list[str] = []
    for child in p_elem.iter():
        if child.tag in (f"{{{W}}}instrText", f"{{{W}}}t") and child.text:
            texts.append(child.text)
    return texts


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------

@pytest.fixture()
def tmp_paths(tmp_path: Path):
    """Return (input_path, output_path) inside a temp directory."""
    inp = tmp_path / "input.docx"
    out = tmp_path / "output.docx"
    return inp, out


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------

class TestStripNumpagesFields:
    """NUMPAGES / SECTIONPAGES paragraphs in headers/footers are stripped."""

    def test_numpages_in_header_stripped_pPr_preserved(self, tmp_paths):
        """Header paragraph with NUMPAGES is emptied; its <w:pPr> survives."""
        inp, out = tmp_paths
        docx_bytes = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": DOCUMENT_XML,
            "word/header1.xml": _make_header_with_numpages(),
            "word/footer1.xml": _make_plain_footer(),
        })
        inp.write_bytes(docx_bytes)

        ok = sanitize_docx(str(inp), str(out), mode="all")
        assert ok is True

        hdr_xml = _read_zip_entry(out.read_bytes(), "word/header1.xml")
        root = _parse_xml(hdr_xml)

        paragraphs = list(root.iter(_ns("p")))
        assert len(paragraphs) == 2, "Header must still contain 2 <w:p> elements"

        # --- First paragraph: untouched ---
        p0 = paragraphs[0]
        assert any("Normal header text" in t for t in _get_p_texts(p0)), \
            "Non-NUMPAGES paragraph must remain intact"

        # --- Second paragraph: stripped, pPr preserved ---
        p1 = paragraphs[1]
        instr_texts = [
            el.text
            for el in p1.iter(_ns("instrText"))
            if el.text
        ]
        assert not any("NUMPAGES" in t.upper() for t in instr_texts), \
            "NUMPAGES instrText must be removed"

        # All <w:r> runs should be gone
        runs = list(p1.iter(_ns("r")))
        assert len(runs) == 0, "All <w:r> runs must be removed from stripped paragraph"

        # <w:pPr> with original alignment preserved
        ppr = p1.find(_ns("pPr"))
        assert ppr is not None, "<w:pPr> must be preserved"
        jc = ppr.find(_ns("jc"))
        assert jc is not None and jc.get(_ns("val")) == "center", \
            "Original <w:jc w:val='center'/> must survive"

    def test_sectionpages_in_footer_stripped_no_pPr(self, tmp_paths):
        """Footer paragraph with SECTIONPAGES is emptied; empty pPr created."""
        inp, out = tmp_paths
        docx_bytes = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": DOCUMENT_XML,
            "word/header1.xml": _make_plain_header(),
            "word/footer1.xml": _make_footer_with_sectionpages(),
        })
        inp.write_bytes(docx_bytes)

        ok = sanitize_docx(str(inp), str(out), mode="all")
        assert ok is True

        ftr_xml = _read_zip_entry(out.read_bytes(), "word/footer1.xml")
        root = _parse_xml(ftr_xml)

        paragraphs = list(root.iter(_ns("p")))
        assert len(paragraphs) == 1

        p0 = paragraphs[0]
        instr_texts = [
            el.text for el in p0.iter(_ns("instrText")) if el.text
        ]
        assert not any("SECTIONPAGES" in t.upper() for t in instr_texts), \
            "SECTIONPAGES instrText must be removed"

        runs = list(p0.iter(_ns("r")))
        assert len(runs) == 0, "Runs must be removed"

        # No original pPr existed → an empty one is created
        ppr = p0.find(_ns("pPr"))
        assert ppr is not None, "An empty <w:pPr> must be created when none existed"

    def test_document_xml_numpages_untouched(self, tmp_paths):
        """NUMPAGES field text in word/document.xml must NOT be stripped."""
        inp, out = tmp_paths
        docx_bytes = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": DOCUMENT_XML,
            "word/header1.xml": _make_header_with_numpages(),
            "word/footer1.xml": _make_plain_footer(),
        })
        inp.write_bytes(docx_bytes)

        ok = sanitize_docx(str(inp), str(out), mode="all")
        assert ok is True

        doc_xml = _read_zip_entry(out.read_bytes(), "word/document.xml")
        root = _parse_xml(doc_xml)

        # The body paragraph containing NUMPAGES instrText must be intact.
        instr_elems = list(root.iter(_ns("instrText")))
        assert len(instr_elems) == 1, "document.xml must still contain the NUMPAGES instrText"
        assert "NUMPAGES" in instr_elems[0].text.upper()

    def test_header_and_footer_both_stripped(self, tmp_paths):
        """Both header and footer contain field paragraphs → both stripped."""
        inp, out = tmp_paths
        docx_bytes = _build_docx({
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": DOCUMENT_XML,
            "word/header1.xml": _make_header_with_numpages(),
            "word/footer1.xml": _make_footer_with_sectionpages(),
        })
        inp.write_bytes(docx_bytes)

        ok = sanitize_docx(str(inp), str(out), mode="all")
        assert ok is True

        out_bytes = out.read_bytes()

        # Header: second paragraph stripped
        hdr_root = _parse_xml(_read_zip_entry(out_bytes, "word/header1.xml"))
        hdr_ps = list(hdr_root.iter(_ns("p")))
        assert len(hdr_ps) == 2
        assert len(list(hdr_ps[1].iter(_ns("r")))) == 0

        # Footer: single paragraph stripped
        ftr_root = _parse_xml(_read_zip_entry(out_bytes, "word/footer1.xml"))
        ftr_ps = list(ftr_root.iter(_ns("p")))
        assert len(ftr_ps) == 1
        assert len(list(ftr_ps[0].iter(_ns("r")))) == 0


class TestNoNumpagesNoChanges:
    """When no NUMPAGES fields are present, output must match input exactly."""

    def test_no_numpages_output_unchanged(self, tmp_paths):
        """Plain header/footer → sanitize_docx produces byte-identical entries."""
        inp, out = tmp_paths

        # Build a document.xml without any NUMPAGES instrText.
        plain_doc = f"""\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
            xmlns:w="{W}">
  <w:body>
    <w:p>
      <w:r><w:t>Just a plain document.</w:t></w:r>
    </w:p>
  </w:body>
</w:document>"""

        files = {
            "[Content_Types].xml": CONTENT_TYPES_XML,
            "word/document.xml": plain_doc,
            "word/header1.xml": _make_plain_header(),
            "word/footer1.xml": _make_plain_footer(),
        }
        docx_bytes = _build_docx(files)
        inp.write_bytes(docx_bytes)

        ok = sanitize_docx(str(inp), str(out), mode="all")
        assert ok is True

        in_zip = zipfile.ZipFile(io.BytesIO(docx_bytes))
        out_zip = zipfile.ZipFile(io.BytesIO(out.read_bytes()))

        in_names = sorted(in_zip.namelist())
        out_names = sorted(out_zip.namelist())
        assert in_names == out_names, "No entries should be added or removed"

        for name in in_names:
            in_data = in_zip.read(name)
            out_data = out_zip.read(name)
            assert in_data == out_data, (
                f"Entry {name!r} must be byte-identical when no NUMPAGES fields exist"
            )
