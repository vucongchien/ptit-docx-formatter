"""Sinh file báo cáo mẫu "lộn xộn" dùng làm ví dụ đầu vào.

    python examples/make_sample.py            # -> examples/input/bao_cao_mau.docx

Nội dung hoàn toàn là giả lập. Định dạng được cố tình làm sai theo đúng những lỗi
hay gặp khi ghép báo cáo từ nhiều nguồn: trộn font, sai cỡ chữ, màu chữ, nền màu,
đoạn trống thừa, bảng lệch lề, code dán từ IDE, hyperlink xanh trong tài liệu tham khảo.
"""
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

OUT = Path(__file__).resolve().parent / "input" / "bao_cao_mau.docx"


def shade(paragraph, color):
    paragraph._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="{color}"/>'))


def styled(paragraph, text, font="Arial", size=11, color=None, bold=None, italic=None):
    run = paragraph.add_run(text)
    run.font.name = font
    run._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:hAnsi"), font)
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    run.bold, run.italic = bold, italic
    return run


def para(doc, text, **kw):
    p = doc.add_paragraph()
    styled(p, text, **kw)
    return p


def hyperlink(paragraph, text, url):
    r_id = paragraph.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    paragraph._p.append(parse_xml(
        f'<w:hyperlink {nsdecls("w", "r")} r:id="{r_id}"><w:r><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>'
        f"<w:t>{text}</w:t></w:r></w:hyperlink>"
    ))


def build():
    doc = Document()

    # Trang bìa dạng bảng 1x1
    cover = doc.add_table(rows=1, cols=1).cell(0, 0)
    for line, size, bold in [("HỌC VIỆN CÔNG NGHỆ BƯU CHÍNH VIỄN THÔNG", 13, True), ("KHOA CÔNG NGHỆ THÔNG TIN", 13, True),
                             ("", 12, False), ("ĐỒ ÁN TỐT NGHIỆP", 18, True),
                             ("HỆ THỐNG QUẢN LÝ THƯ VIỆN SỐ", 16, True), ("Sinh viên: Nguyễn Văn A", 13, False)]:
        p = cover.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        styled(p, line, font="Calibri", size=size, bold=bold)

    doc.add_heading("LỜI CẢM ƠN", level=1)
    para(doc, "Em xin chân thành cảm ơn thầy cô hướng dẫn đã tận tình chỉ bảo trong suốt quá trình thực hiện đồ án.",
         font="Calibri", size=11)
    doc.add_paragraph()

    doc.add_heading("MỤC LỤC", level=1)
    para(doc, "CHƯƠNG 1. TỔNG QUAN ĐỀ TÀI ........................ 1", font="Arial", size=10, color="1F4E79")

    doc.add_heading("MỞ ĐẦU", level=1)
    para(doc, "Trong bối cảnh chuyển đổi số, nhu cầu tra cứu và mượn tài liệu trực tuyến tại các thư viện ngày càng tăng. "
              "Đồ án xây dựng một hệ thống quản lý thư viện số giúp tự động hoá các nghiệp vụ mượn, trả và gia hạn.",
         font="Arial", size=11)

    h = doc.add_heading("CHƯƠNG 1. TỔNG QUAN ĐỀ TÀI", level=1)
    for r in h.runs:
        r.font.color.rgb = RGBColor(0x2F, 0x54, 0x96)
    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_heading("1.1. Đặt vấn đề", level=2)

    p = doc.add_paragraph()
    styled(p, "Hiện nay quy trình mượn sách vẫn được ghi chép thủ công, ", font="Calibri", size=13)
    styled(p, "dễ sai sót và khó thống kê", font="Arial", size=11, color="C00000", bold=True)
    styled(p, ". Hệ thống mới cần đáp ứng được hàng nghìn lượt tra cứu mỗi ngày.", font="Times New Roman", size=12)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    p = para(doc, "Đoạn văn này được dán từ trang web nên còn giữ nền vàng\nvà một ngắt dòng mềm ở giữa câu.",
             font="Verdana", size=10)
    shade(p, "FFF2CC")

    doc.add_heading("1.2. Kiến trúc hệ thống", level=2)
    doc.add_paragraph().add_run().add_picture(str(Path(__file__).resolve().parent / "assets" / "kien_truc.png"), width=Cm(19))
    para(doc, "Hình 1.1: Kiến trúc tổng quan của hệ thống", font="Arial", size=12, bold=True)

    doc.add_heading("1.3. Mô hình dữ liệu", level=2)
    para(doc, "Bảng dưới đây mô tả thực thể Sách trong cơ sở dữ liệu:", font="Calibri", size=11)
    table = doc.add_table(rows=4, cols=3)
    table.style = "Light Grid Accent 1"
    for i, row in enumerate([("Thuộc tính", "Kiểu dữ liệu", "Mô tả"), ("id", "UUID", "Khoá chính"),
                             ("title", "VARCHAR(255)", "Tên sách"), ("published_at", "DATE", "Ngày xuất bản")]):
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            cell.text = value
            cell.paragraphs[0].runs[0].font.name = "Calibri"
            cell.paragraphs[0].runs[0].font.size = Pt(12)
    para(doc, "Bảng 1.1: Thực thể Sách", font="Arial", size=12)

    doc.add_heading("1.4. Giao diện lập trình", level=2)
    para(doc, "Ví dụ phản hồi của API tra cứu sách:", font="Calibri", size=11)
    for line in ['{', '"id": "8f14e45f-ea7e-4c3b-9d0e-1a2b3c4d5e6f",', '"title": "Cấu trúc dữ liệu và giải thuật",',
                 '"available": true', '}']:
        p = para(doc, line, font="Consolas", size=9, color="A31515")
        shade(p, "F2F2F2")
    para(doc, "Cấu trúc thư mục mã nguồn:", font="Calibri", size=11)
    for line in ["library-app/", "├── cmd/server/main.go", "├── internal/catalog/", "└── migrations/"]:
        para(doc, line, font="Courier New", size=9)


    doc.add_heading("DANH MỤC TÀI LIỆU THAM KHẢO", level=1)
    para(doc, "Tiếng Việt:", font="Arial", size=12)
    para(doc, "[1] Nguyễn Văn B (2020), Giáo trình Cơ sở dữ liệu, NXB Giáo dục, Hà Nội.", font="Calibri", size=11)
    para(doc, "Danh mục các Website tham khảo:", font="Arial", size=12)
    p = doc.add_paragraph("[2] Tài liệu python-docx, ")
    hyperlink(p, "https://python-docx.readthedocs.io", "https://python-docx.readthedocs.io")

    doc.add_heading("PHỤ LỤC", level=1)
    para(doc, "Phụ lục A: Hướng dẫn cài đặt hệ thống.", font="Calibri", size=11)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print(f"Created {OUT}")


if __name__ == "__main__":
    build()
