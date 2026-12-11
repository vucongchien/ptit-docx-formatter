"""Kiểm tra hồi quy trên file ví dụ trong examples/: đầu vào hiện tại phải cho ra đúng các thuộc tính mong đợi."""
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import ptit_docx_format as fmt  # noqa: E402

SAMPLE = ROOT / "examples" / "input" / "bao_cao_mau.docx"


def _fonts(doc):
    for p in doc.paragraphs:
        for r in p.runs:
            if r.text.strip():
                yield r.font.name


def test_example_is_fully_normalised(tmp_path):
    out = tmp_path / "out.docx"
    stats = fmt.format_document(SAMPLE, out)
    assert {k: stats[k] for k in ("removed_empty", "styled_tables", "code_blocks")} == \
        {"removed_empty": 3, "styled_tables": 1, "code_blocks": 9}

    doc = Document(out)
    assert set(_fonts(doc)) == {"Times New Roman"}
    stray = [p for p in doc.paragraphs if not p.text.strip() and not p._p.xpath(".//w:drawing | ./w:pPr/w:sectPr")]
    assert not stray  # chỉ còn đoạn chứa ảnh hoặc dấu ngắt section

    by_text = {p.text: p for p in doc.paragraphs}
    assert by_text["Hình 1.1: Kiến trúc tổng quan của hệ thống"].alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert "Đoạn văn này được dán từ trang web nên còn giữ nền vàng và một ngắt dòng mềm ở giữa câu." in by_text
    assert not doc.element.body.xpath(".//w:hyperlink")
    for r in by_text["CHƯƠNG 1. TỔNG QUAN ĐỀ TÀI"].runs:
        assert r.font.size == Pt(14) and r.font.bold
