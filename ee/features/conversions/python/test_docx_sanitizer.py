"""Tests for docx-sanitizer: unwrap_sdt() and sanitize_docx(mode='sdt')."""

import importlib.util
import io
import os
import zipfile

import pytest

# ---------------------------------------------------------------------------
# Import the sanitizer module (filename contains a hyphen)
# ---------------------------------------------------------------------------

_MODULE_PATH = os.path.join(
    os.path.dirname(__file__), "docx-sanitizer.py"
)

_spec = importlib.util.spec_from_file_location("docx_sanitizer", _MODULE_PATH)
_mod = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_mod)

unwrap_sdt = _mod.unwrap_sdt
sanitize_docx = _mod.sanitize_docx


# ===================================================================
# unwrap_sdt() — 单元测试
# ===================================================================

class TestUnwrapSdt:
    """直接测试 unwrap_sdt() 函数的各种情况。"""

    # -- 基本功能 --

    def test_single_sdt_unwrapped(self):
        """单个 SDT 块应只保留 <w:sdtContent> 内部内容。"""
        xml = (
            "<w:body>"
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='toc'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        assert count == 1
        assert "<w:sdt>" not in result
        assert "<w:sdtPr>" not in result
        assert "<w:sdtContent>" not in result
        assert "</w:sdtContent>" not in result
        assert "</w:sdt>" not in result
        # 内部内容保留
        assert "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>" in result
        # 外层结构保留
        assert result.startswith("<w:body>")
        assert result.endswith("</w:body>")

    def test_multiple_consecutive_sdts(self):
        """连续多个 SDT 块应全部展开，count 与数量一致。"""
        sdt_block = (
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='x'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p><w:r><w:t>{idx}</w:t></w:r></w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
        )
        xml = "<w:body>" + sdt_block.format(idx="A") + sdt_block.format(idx="B") + sdt_block.format(idx="C") + "</w:body>"

        result, count = unwrap_sdt(xml)

        assert count == 3
        assert "<w:sdt>" not in result
        assert "<w:t>A</w:t>" in result
        assert "<w:t>B</w:t>" in result
        assert "<w:t>C</w:t>" in result

    def test_sdt_with_multiline_content(self):
        """SDT 内部内容跨行时也应正确展开（re.DOTALL 覆盖 sdtContent 内部）。

        注意：正则要求 <w:sdt>、<w:sdtPr>、<w:sdtContent> 标签之间无空白，
        但 sdtContent 内部的内容可以跨行。
        """
        xml = (
            "<w:body>"
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='toc'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p>\n<w:r><w:t>Multi\nLine</w:t></w:r>\n</w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        assert count == 1
        assert "<w:sdt>" not in result
        assert "Multi\nLine" in result

    # -- 异常 / 边界情况 --

    def test_no_sdt_returns_unchanged(self):
        """没有 SDT 块时原样返回，count=0。"""
        xml = "<w:body><w:p><w:r><w:t>Plain</w:t></w:r></w:p></w:body>"
        result, count = unwrap_sdt(xml)

        assert count == 0
        assert result == xml

    def test_incomplete_sdt_no_content_tag(self):
        """缺少 <w:sdtContent> 的不完整 SDT 块应保持原样，count=0。"""
        xml = (
            "<w:body>"
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='broken'/></w:sdtPr>"
            "</w:sdt>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        assert count == 0
        assert result == xml

    def test_sdt_missing_sdtpr_kept_as_is(self):
        """SDT 块缺少 <w:sdtPr> 时正则不匹配，应保持原样。"""
        xml = (
            "<w:body>"
            "<w:sdt>"
            "<w:sdtContent><w:p/></w:sdtContent>"
            "</w:sdt>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        # 正则要求 <w:sdtPr> 存在，因此不匹配
        assert count == 0
        assert result == xml

    def test_whitespace_between_tags_not_matched(self):
        """<w:sdt> 与 <w:sdtPr> 之间有空白时正则不匹配——记录当前行为。"""
        xml = (
            "<w:body>"
            "<w:sdt>\n"
            "<w:sdtPr><w:alias w:val='x'/></w:sdtPr>"
            "<w:sdtContent><w:p/></w:sdtContent>"
            "</w:sdt>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        assert count == 0
        assert result == xml

    def test_unclosed_sdt_block(self):
        """未闭合的 <w:sdt> 不应被处理。"""
        xml = (
            "<w:body>"
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='x'/></w:sdtPr>"
            "<w:sdtContent><w:p/></w:sdtContent>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        assert count == 0
        assert result == xml

    # -- 段落顺序 --

    def test_normal_paragraph_order_preserved(self):
        """SDT 块前后的普通段落顺序不能被打乱。"""
        xml = (
            "<w:body>"
            "<w:p><w:r><w:t>Before1</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>Before2</w:t></w:r></w:p>"
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='toc'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p><w:r><w:t>Inside</w:t></w:r></w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
            "<w:p><w:r><w:t>After1</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>After2</w:t></w:r></w:p>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        assert count == 1
        # 验证段落顺序
        positions = [
            result.index("Before1"),
            result.index("Before2"),
            result.index("Inside"),
            result.index("After1"),
            result.index("After2"),
        ]
        assert positions == sorted(positions)

    def test_mixed_sdt_and_paragraphs_order(self):
        """多个 SDT 与普通段落交错时，整体顺序不变。"""
        sdt = (
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='x'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p><w:r><w:t>{t}</w:t></w:r></w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
        )
        xml = (
            "<w:body>"
            "<w:p><w:r><w:t>P1</w:t></w:r></w:p>"
            + sdt.format(t="S1") +
            "<w:p><w:r><w:t>P2</w:t></w:r></w:p>"
            + sdt.format(t="S2") +
            "<w:p><w:r><w:t>P3</w:t></w:r></w:p>"
            "</w:body>"
        )
        result, count = unwrap_sdt(xml)

        assert count == 2
        positions = [
            result.index("P1"),
            result.index("S1"),
            result.index("P2"),
            result.index("S2"),
            result.index("P3"),
        ]
        assert positions == sorted(positions)


# ===================================================================
# sanitize_docx(mode="sdt") — 集成测试（最小 docx）
# ===================================================================

def _build_minimal_docx(document_xml: str) -> bytes:
    """构建一个包含指定 document.xml 内容的最小合法 docx（zip 格式）。"""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '</Types>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        '</Relationships>'
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", document_xml)
    return buf.getvalue()


def _read_document_xml(docx_bytes: bytes) -> str:
    """从 docx 字节流中读取 word/document.xml 内容。"""
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        return zf.read("word/document.xml").decode("utf-8")


class TestSanitizeDocxSdt:
    """用最小 docx 验证 sanitize_docx(..., mode='sdt') 写回 document.xml。"""

    def test_sdt_mode_unwraps_and_writes_back(self, tmp_path):
        """mode='sdt' 应展开 SDT 块并将修改写回输出 docx 的 document.xml。"""
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body>"
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='toc'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p><w:r><w:t>TOC Entry</w:t></w:r></w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
            "</w:body>"
            "</w:document>"
        )
        input_bytes = _build_minimal_docx(doc_xml)
        in_file = tmp_path / "input.docx"
        out_file = tmp_path / "output.docx"
        in_file.write_bytes(input_bytes)

        ok = sanitize_docx(str(in_file), str(out_file), mode="sdt")

        assert ok is True
        assert out_file.exists()

        result_xml = _read_document_xml(out_file.read_bytes())
        assert "<w:sdt>" not in result_xml
        assert "<w:sdtContent>" not in result_xml
        assert "TOC Entry" in result_xml

    def test_sdt_mode_no_sdt_unchanged(self, tmp_path):
        """mode='sdt' 且无 SDT 块时，document.xml 内容不变。"""
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body>"
            "<w:p><w:r><w:t>Clean</w:t></w:r></w:p>"
            "</w:body>"
            "</w:document>"
        )
        input_bytes = _build_minimal_docx(doc_xml)
        in_file = tmp_path / "input.docx"
        out_file = tmp_path / "output.docx"
        in_file.write_bytes(input_bytes)

        ok = sanitize_docx(str(in_file), str(out_file), mode="sdt")

        assert ok is True
        result_xml = _read_document_xml(out_file.read_bytes())
        assert "Clean" in result_xml

    def test_sdt_mode_multiple_blocks(self, tmp_path):
        """mode='sdt' 应展开多个 SDT 块并全部写回。"""
        sdt = (
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='x'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p><w:r><w:t>{t}</w:t></w:r></w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
        )
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body>"
            + sdt.format(t="Block1")
            + sdt.format(t="Block2")
            + "</w:body>"
            "</w:document>"
        )
        input_bytes = _build_minimal_docx(doc_xml)
        in_file = tmp_path / "input.docx"
        out_file = tmp_path / "output.docx"
        in_file.write_bytes(input_bytes)

        ok = sanitize_docx(str(in_file), str(out_file), mode="sdt")

        assert ok is True
        result_xml = _read_document_xml(out_file.read_bytes())
        assert "<w:sdt>" not in result_xml
        assert "Block1" in result_xml
        assert "Block2" in result_xml

    def test_rtl_mode_does_not_touch_sdt(self, tmp_path):
        """mode='rtl' 不应处理 SDT 块（仅 rtl 模式不触发 unwrap）。"""
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body>"
            "<w:sdt>"
            "<w:sdtPr><w:alias w:val='toc'/></w:sdtPr>"
            "<w:sdtContent>"
            "<w:p><w:r><w:t>Keep Me</w:t></w:r></w:p>"
            "</w:sdtContent>"
            "</w:sdt>"
            "</w:body>"
            "</w:document>"
        )
        input_bytes = _build_minimal_docx(doc_xml)
        in_file = tmp_path / "input.docx"
        out_file = tmp_path / "output.docx"
        in_file.write_bytes(input_bytes)

        ok = sanitize_docx(str(in_file), str(out_file), mode="rtl")

        assert ok is True
        result_xml = _read_document_xml(out_file.read_bytes())
        # rtl 模式不做 SDT 展开，<w:sdt> 应仍然存在
        assert "<w:sdt>" in result_xml
        assert "Keep Me" in result_xml
