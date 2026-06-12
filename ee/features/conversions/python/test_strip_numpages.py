"""Regression tests for strip_numpages_fields_in_hf() via sanitize_docx()."""

import io
import os
import sys
import tempfile
import textwrap
import zipfile
import xml.etree.ElementTree as ET

import pytest

sys.path.insert(0, os.path.dirname(__file__))
from importlib import import_module

sanitizer = import_module("docx-sanitizer")
sanitize_docx = sanitizer.sanitize_docx

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

CONTENT_TYPES_XML = textwrap.dedent("""\
    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="xml" ContentType="application/xml"/>
      <Default Extension="rels"
               ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/word/document.xml"
                ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>
""")

RELS_XML = textwrap.dedent("""\
    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1"
                    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
                    Target="word/document.xml"/>
    </Relationships>
""")

MINIMAL_DOCUMENT_XML = textwrap.dedent("""\
    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        <w:p><w:r><w:t>Hello</w:t></w:r></w:p>
      </w:body>
    </w:document>
""")


def _make_hf_xml(tag: str, paragraphs_xml: str) -> str:
    """Build a header (w:hdr) or footer (w:ftr) XML string."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:{tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'{paragraphs_xml}'
        f'</w:{tag}>\n'
    )


def _numpages_paragraph(field_name: str = "NUMPAGES",
                         ppr_inner: str = '<w:jc w:val="center"/>') -> str:
    """A paragraph containing a NUMPAGES / SECTIONPAGES instrText field."""
    return textwrap.dedent(f"""\
        <w:p>
          <w:pPr>{ppr_inner}</w:pPr>
          <w:r><w:rPr><w:b/></w:rPr><w:instrText> {field_name} </w:instrText></w:r>
          <w:r><w:t>99</w:t></w:r>
        </w:p>""")


def _plain_paragraph(text: str = "plain") -> str:
    return f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'


def _build_docx(extra_files: dict[str, str] | None = None,
                document_xml: str | None = None) -> bytes:
    """Build a minimal in-memory .docx (ZIP) and return its bytes."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", RELS_XML)
        zf.writestr("word/document.xml", document_xml or MINIMAL_DOCUMENT_XML)
        for name, content in (extra_files or {}).items():
            zf.writestr(name, content)
    return buf.getvalue()


def _run_sanitize(docx_bytes: bytes) -> bytes:
    """Write *docx_bytes* to a temp file, run sanitize_docx(mode='all'),
    and return the output bytes."""
    with tempfile.TemporaryDirectory() as td:
        inp = os.path.join(td, "in.docx")
        out = os.path.join(td, "out.docx")
        with open(inp, "wb") as f:
            f.write(docx_bytes)
        ok = sanitize_docx(inp, out, mode="all")
        assert ok, "sanitize_docx returned False"
        with open(out, "rb") as f:
            return f.read()


def _read_entry(docx_bytes: bytes, entry: str) -> str:
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        return zf.read(entry).decode("utf-8")


def _parse_entry(docx_bytes: bytes, entry: str) -> ET.Element:
    return ET.fromstring(_read_entry(docx_bytes, entry))


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------


class TestNumpagesStrippedInHeaderFooter:
    """NUMPAGES / SECTIONPAGES paragraphs in headers/footers should be
    replaced with an empty <w:p> that retains the original <w:pPr>."""

    def test_header_numpages_replaced(self):
        header_xml = _make_hf_xml("hdr", _numpages_paragraph("NUMPAGES"))
        src = _build_docx({"word/header1.xml": header_xml})
        result = _run_sanitize(src)

        root = _parse_entry(result, "word/header1.xml")
        paras = root.findall(f".//{{{W_NS}}}p")
        assert len(paras) == 1

        p = paras[0]
        # instrText must be gone
        assert p.find(f".//{{{W_NS}}}instrText") is None
        # pPr preserved with the original jc value
        ppr = p.find(f"{{{W_NS}}}pPr")
        assert ppr is not None
        jc = ppr.find(f"{{{W_NS}}}jc")
        assert jc is not None and jc.get(f"{{{W_NS}}}val") == "center"
        # no other children besides pPr
        assert len(list(p)) == 1

    def test_footer_sectionpages_replaced(self):
        footer_xml = _make_hf_xml("ftr", _numpages_paragraph("SECTIONPAGES"))
        src = _build_docx({"word/footer1.xml": footer_xml})
        result = _run_sanitize(src)

        root = _parse_entry(result, "word/footer1.xml")
        p = root.findall(f".//{{{W_NS}}}p")[0]
        assert p.find(f".//{{{W_NS}}}instrText") is None
        assert p.find(f"{{{W_NS}}}pPr") is not None
        assert len(list(p)) == 1

    def test_ppr_preserved_when_absent(self):
        """When the original paragraph has no <w:pPr>, a bare one is added."""
        para = textwrap.dedent("""\
            <w:p>
              <w:r><w:instrText> NUMPAGES </w:instrText></w:r>
            </w:p>""")
        header_xml = _make_hf_xml("hdr", para)
        src = _build_docx({"word/header1.xml": header_xml})
        result = _run_sanitize(src)

        root = _parse_entry(result, "word/header1.xml")
        p = root.findall(f".//{{{W_NS}}}p")[0]
        assert p.find(f".//{{{W_NS}}}instrText") is None
        ppr = p.find(f"{{{W_NS}}}pPr")
        assert ppr is not None
        assert len(list(p)) == 1

    def test_non_numpages_paragraph_untouched(self):
        """A plain paragraph in the same header should survive intact."""
        paras = _numpages_paragraph() + "\n" + _plain_paragraph("keep me")
        header_xml = _make_hf_xml("hdr", paras)
        src = _build_docx({"word/header1.xml": header_xml})
        result = _run_sanitize(src)

        root = _parse_entry(result, "word/header1.xml")
        ps = root.findall(f".//{{{W_NS}}}p")
        assert len(ps) == 2
        # second paragraph should still have its text
        texts = [t.text for t in ps[1].iter(f"{{{W_NS}}}t")]
        assert "keep me" in texts


class TestDocumentBodyNotTouched:
    """NUMPAGES in word/document.xml must NOT be stripped."""

    def test_body_numpages_preserved(self):
        doc_xml = textwrap.dedent("""\
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:body>
                <w:p>
                  <w:r><w:instrText> NUMPAGES </w:instrText></w:r>
                </w:p>
              </w:body>
            </w:document>
        """)
        src = _build_docx(document_xml=doc_xml)
        result = _run_sanitize(src)

        root = _parse_entry(result, "word/document.xml")
        instrs = list(root.iter(f"{{{W_NS}}}instrText"))
        assert len(instrs) == 1
        assert "NUMPAGES" in instrs[0].text


class TestNoNumpagesNoChange:
    """When no NUMPAGES fields exist, header/footer file contents should
    pass through unmodified."""

    def test_clean_header_unchanged(self):
        plain_header = _make_hf_xml("hdr", _plain_paragraph("page title"))
        src = _build_docx({"word/header1.xml": plain_header})
        result = _run_sanitize(src)

        assert _read_entry(result, "word/header1.xml") == plain_header

    def test_clean_footer_unchanged(self):
        plain_footer = _make_hf_xml("ftr", _plain_paragraph("page footer"))
        src = _build_docx({"word/footer1.xml": plain_footer})
        result = _run_sanitize(src)

        assert _read_entry(result, "word/footer1.xml") == plain_footer
