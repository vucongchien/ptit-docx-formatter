"""Bố cục trang theo QĐ 449: khổ giấy, lề, phân section, đánh số trang, header/footer, bìa."""
import json
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import ptit_docx_format as fmt  # noqa: E402

SAMPLE = ROOT / "examples" / "input" / "bao_cao_mau.docx"
COVER = json.loads((ROOT / "examples" / "cover.json").read_text(encoding="utf-8"))


def _num_formats(doc):
    out = []
    for s in doc.sections:
        el = s._sectPr.find(qn("w:pgNumType"))
        out.append(None if el is None else el.get(qn("w:fmt")))
    return out


def _close(a, b):
    return abs(a - b) < Cm(0.01)


def test_sections_numbering_and_margins(tmp_path):
    out = tmp_path / "out.docx"
    stats = fmt.format_document(SAMPLE, out)
    doc = Document(out)
    assert stats["sections"] == 3
    assert _num_formats(doc) == [None, "lowerRoman", "decimal"]  # bìa | i, ii | 1, 2
    for s in doc.sections:
        assert _close(s.page_width, Cm(21)) and _close(s.page_height, Cm(29.7))
        assert _close(s.left_margin, Cm(3)) and _close(s.right_margin, Cm(2))
        assert _close(s.top_margin, Cm(2)) and _close(s.bottom_margin, Cm(2))
    cover, front, main = doc.sections
    assert cover._sectPr.find(qn("w:pgBorders")) is not None
    assert cover.header.is_linked_to_previous  # bìa không có header
    assert not front.header.is_linked_to_previous and main.header.is_linked_to_previous
    header_xml = front.header._element.xml
    assert "Đồ án tốt nghiệp Đại học" in header_xml and "STYLEREF" in header_xml
    assert 'w:instr="PAGE"' in front.footer._element.xml


def test_chapters_start_on_new_page(tmp_path):
    out = tmp_path / "out.docx"
    fmt.format_document(SAMPLE, out)
    doc = Document(out)
    h1 = [p for p in doc.paragraphs if p.style.name == "Heading 1"]
    assert h1 and all(p.paragraph_format.page_break_before for p in h1)


def test_generated_cover_replaces_old_one(tmp_path):
    out = tmp_path / "out.docx"
    fmt.format_document(SAMPLE, out, cover=COVER, footer_left="Nguyễn Văn A")
    doc = Document(out)
    texts = [p.text for p in doc.paragraphs]
    assert texts[:2] == ["BỘ KHOA HỌC VÀ CÔNG NGHỆ", "HỌC VIỆN CÔNG NGHỆ BƯU CHÍNH VIỄN THÔNG"]
    assert any(COVER["title"] in t for t in texts)
    assert any("NĂM 2026" in t for t in texts)
    assert len(doc.tables) == 1  # bảng bìa cũ đã được thay, chỉ còn bảng dữ liệu
    assert "Nguyễn Văn A" in doc.sections[1].footer._element.xml


def test_no_layout_keeps_single_section(tmp_path):
    out = tmp_path / "out.docx"
    stats = fmt.format_document(SAMPLE, out, layout=False)
    assert "sections" not in stats
    assert len(Document(out).sections) == 1


def test_cover_title_size_in_range():
    for title in ("AI", "Hệ thống quản lý thư viện số",
                  "Xây dựng nền tảng huấn luyện thể hình cá nhân hoá ứng dụng thị giác máy tính và mô hình ngôn ngữ lớn"):
        assert 16 <= fmt.cover_title_size(title) <= 30
