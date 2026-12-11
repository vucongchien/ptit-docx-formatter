"""Smoke test: dựng một .docx giả lập "lộn xộn", chạy formatter và kiểm tra kết quả."""
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Cm

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import ptit_docx_format as fmt  # noqa: E402


@pytest.fixture()
def messy_docx(tmp_path):
    doc = Document()
    doc.add_paragraph("LỜI CẢM ƠN")
    doc.add_heading("CHƯƠNG 1. TỔNG QUAN", level=1)
    doc.add_paragraph("")  # đoạn trống thừa
    doc.add_heading("1.1. Đặt vấn đề", level=2)
    body = doc.add_paragraph("Đây là một đoạn văn thân bài.")
    body.runs[0].font.name = "Arial"
    body.runs[0].font.size = Pt(15)
    doc.add_paragraph("Dòng một\ndòng hai.")  # ngắt dòng mềm
    doc.add_paragraph('"weights": [1, 2, 3]')
    doc.add_paragraph("Hình 1.1: Kiến trúc tổng quan")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text, table.cell(0, 1).text = "Cột A", "Cột B"
    table.cell(1, 0).text, table.cell(1, 1).text = "1", "2"
    src = tmp_path / "messy.docx"
    doc.save(src)
    return src


def test_format_document(messy_docx, tmp_path):
    out = tmp_path / "out.docx"
    stats = fmt.format_document(messy_docx, out)
    assert out.exists()
    assert stats["removed_empty"] >= 1
    assert stats["styled_tables"] == 1
    assert stats["code_blocks"] == 1

    doc = Document(out)
    by_text = {p.text: p for p in doc.paragraphs}

    h1 = by_text["CHƯƠNG 1. TỔNG QUAN"]
    assert h1.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert h1.runs[0].font.size == Pt(14) and h1.runs[0].font.bold

    h2 = by_text["1.1. Đặt vấn đề"]
    assert h2.runs[0].font.size == Pt(13)

    body = by_text["Đây là một đoạn văn thân bài."]
    assert body.runs[0].font.name == "Times New Roman"
    assert body.runs[0].font.size == Pt(12)
    assert body.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert abs(body.paragraph_format.first_line_indent - Cm(1.0)) < Cm(0.01)  # Word lưu theo twip nên có sai số làm tròn

    assert "Dòng một dòng hai." in by_text, "ngắt dòng mềm phải thành dấu cách"

    caption = by_text["Hình 1.1: Kiến trúc tổng quan"]
    assert caption.alignment == WD_ALIGN_PARAGRAPH.CENTER and caption.runs[0].font.italic

    header_cell = doc.tables[0].cell(0, 0).paragraphs[0]
    assert header_cell.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert header_cell.runs[0].font.bold and header_cell.runs[0].font.size == Pt(10)


def test_cli_refuses_to_overwrite_input(messy_docx):
    with pytest.raises(SystemExit):
        fmt.main([str(messy_docx), "-o", str(messy_docx)])


def test_cli_default_output_name(messy_docx):
    fmt.main([str(messy_docx)])
    assert messy_docx.with_name("messy_formatted.docx").exists()
