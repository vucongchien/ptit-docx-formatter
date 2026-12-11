#!/usr/bin/env python3
"""ptit-docx-formatter: chuẩn hoá định dạng báo cáo/đồ án .docx theo QĐ 449 (PTIT).

Cách dùng:
    python ptit_docx_format.py bao_cao.docx
    python ptit_docx_format.py bao_cao.docx -o bao_cao_chuan.docx
    python ptit_docx_format.py bao_cao.docx --code-prefix "my-repo/" --code-prefix "$ make"
"""
import argparse
import re
import sys
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

__version__ = "1.1.0"

FONT = "Times New Roman"
BLACK = RGBColor(0, 0, 0)
PAGE_CONTENT_WIDTH_TWIPS = 9072  # 16.0 cm (A4 21cm - left 3cm - right 2cm)
MAX_IMG_EMU = int(15.5 * 360000)


def force_tnr_rpr(rPr, size_pt=None, bold=None, italic=None, black=True, no_underline=False):
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rFonts.get(qn(attr)) is not None:
            del rFonts.attrib[qn(attr)]
    if size_pt is not None:
        half = str(int(round(size_pt * 2)))
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), half)
    if bold is not None:
        for tag in ("w:b", "w:bCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), "1" if bold else "0")
    if italic is not None:
        for tag in ("w:i", "w:iCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), "1" if italic else "0")
    if black:
        for col in list(rPr.findall(qn("w:color"))):
            rPr.remove(col)
        c = OxmlElement("w:color")
        c.set(qn("w:val"), "000000")
        rPr.append(c)
    if no_underline:
        for u in list(rPr.findall(qn("w:u"))):
            rPr.remove(u)
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "none")
        rPr.append(u)


def force_run(run, size_pt=None, bold=None, italic=None, no_underline=False):
    rPr = run._r.get_or_add_rPr()
    force_tnr_rpr(rPr, size_pt=size_pt, bold=bold, italic=italic, black=True, no_underline=no_underline)


MONO_FONTS = ("consolas", "courier new", "cascadia", "jetbrains mono", "fira code", "source code pro", "menlo", "monaco")
CODE_PREFIXES = [
    "syntax = ", "package ", "import ", "from ", "func ", "def ", "class ", "const ", "let ", "var ",
    "$ ", "> ", "# ", "//", "/*", "{", "}", "[", "]", "<?xml", "SELECT ", "CREATE ", "INSERT ",
]
JSON_KEY_RE = re.compile(r'^"[\w\-. ]+"\s*:')
TREE_CHARS = ("├──", "└──", "│   ")


def _run_is_monospace(run):
    rFonts = run._r.find(qn("w:rPr") + "/" + qn("w:rFonts")) if run._r.find(qn("w:rPr")) is not None else None
    if rFonts is None:
        return False
    name = (rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi")) or "").lower()
    return any(m in name for m in MONO_FONTS)


def is_code_paragraph(p):
    """Nhận diện đoạn mã / JSON / cây thư mục bằng heuristic chung (không phụ thuộc nội dung cụ thể)."""
    t = p.text.strip()
    if not t:
        return False
    if t.startswith(tuple(CODE_PREFIXES)):
        return True
    if JSON_KEY_RE.match(t):
        return True
    if any(ch in t for ch in TREE_CHARS):
        return True
    runs = [r for r in p.runs if r.text.strip()]
    return bool(runs) and all(_run_is_monospace(r) for r in runs)


def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcMar"))
    if old is not None:
        tcPr.remove(old)
    tcPr.append(parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    ))


def fit_and_style_table(table):
    """Định dạng 100% bảng dữ liệu theo đúng 1 form thống nhất:
    - Rộng vừa khít lề 16.0 cm (tblInd=0, tblW=9072, fixed layout)
    - Full viền đen (#000000) cả 6 cạnh (top, bottom, left, right, insideH, insideV) kể cả hàng 0
    - Nền trắng 100% (xóa toàn bộ shading & tcBorders riêng cấp ô)
    - Hàng tiêu đề (row 0): căn giữa, in đậm, 10 pt Times New Roman, tự lặp khi sang trang
    - Toàn bộ ô dữ liệu (row >= 1): căn trái (LEFT), 10 pt Times New Roman, indent = 0
    """
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    tblPr = table._tbl.tblPr
    for tag in ("w:tblInd", "w:tblW", "w:tblLayout", "w:tblBorders", "w:tblLook", "w:tblStyle"):
        el = tblPr.find(qn(tag))
        if el is not None:
            tblPr.remove(el)
    tblPr.append(parse_xml(f'<w:tblInd {nsdecls("w")} w:w="0" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{PAGE_CONTENT_WIDTH_TWIPS}" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '  <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '  <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
    ))

    # Scale tblGrid về đúng PAGE_CONTENT_WIDTH_TWIPS
    tblGrid = table._tbl.find(qn("w:tblGrid"))
    col_widths = []
    if tblGrid is not None:
        gcs = tblGrid.findall(qn("w:gridCol"))
        raw_w = [max(400, int(float(gc.get(qn("w:w"), "1000")))) for gc in gcs]
        total_w = sum(raw_w) or 1
        col_widths = [int(round(w * PAGE_CONTENT_WIDTH_TWIPS / total_w)) for w in raw_w]
        if col_widths:
            col_widths[-1] += PAGE_CONTENT_WIDTH_TWIPS - sum(col_widths)
        for gc, w in zip(gcs, col_widths):
            gc.set(qn("w:w"), str(w))

    for r_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0 and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))

        # Xử lý từng <w:tc> duy nhất trong hàng (tránh chạm 2 lần ô merge)
        seen_tcs = set()
        col_cursor = 0
        for cell in row.cells:
            tc = cell._tc
            if id(tc) in seen_tcs:
                continue
            seen_tcs.add(id(tc))
            tcPr = tc.get_or_add_tcPr()
            # Xóa mọi viền riêng cấp ô & nền màu để viền đen full 100% thống nhất
            for tag in ("w:tcBorders", "w:shd", "w:vAlign"):
                for el in list(tcPr.findall(qn(tag))):
                    tcPr.remove(el)
            tcPr.append(parse_xml(f'<w:vAlign {nsdecls("w")} w:val="{"center" if r_idx == 0 else "top"}"/>'))
            # Gán lại tcW khớp gridCol
            gridSpan_el = tcPr.find(qn("w:gridSpan"))
            span = int(gridSpan_el.get(qn("w:val"), "1")) if gridSpan_el is not None else 1
            if col_widths and col_cursor < len(col_widths):
                w_sum = sum(col_widths[col_cursor : col_cursor + span])
                for old_w in list(tcPr.findall(qn("w:tcW"))):
                    tcPr.remove(old_w)
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{w_sum}" w:type="dxa"/>'))
            col_cursor += span
            set_cell_margins(cell, top=60, bottom=60, left=100, right=100)

            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.line_spacing = 1.1
                p.paragraph_format.first_line_indent = Pt(0)
                p.paragraph_format.left_indent = Pt(0)
                p.paragraph_format.right_indent = Pt(0)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if r_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
                for run in p.runs:
                    force_run(run, size_pt=10, bold=(True if r_idx == 0 else None), no_underline=False)


def clamp_images(p):
    for ext in p._p.xpath(".//wp:extent | .//a:ext"):
        cx = ext.get("cx")
        cy = ext.get("cy")
        if cx and cy:
            cx_i, cy_i = int(cx), int(cy)
            if cx_i > MAX_IMG_EMU:
                ratio = MAX_IMG_EMU / cx_i
                ext.set("cx", str(MAX_IMG_EMU))
                ext.set("cy", str(int(cy_i * ratio)))


def format_document(src, out, layout=True, cover=None, header_left="Đồ án tốt nghiệp Đại học", footer_left="", base_dir=None):
    """Đọc src, chuẩn hoá và ghi ra out. Trả về dict thống kê."""
    doc = Document(str(src))

    # 1. Ép font Times New Roman cho toàn bộ styles (docDefaults, Normal, Heading, TOC, Hyperlink)
    rPrDef = doc.styles.element.xpath(".//w:docDefaults/w:rPrDefault/w:rPr")
    for rPr in rPrDef:
        force_tnr_rpr(rPr, size_pt=12, black=True)
    for s in doc.styles:
        if not s.name:
            continue
        rPr = s._element.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            s._element.append(rPr)
        low = s.name.lower()
        if low in ("hyperlink", "followedhyperlink"):
            force_tnr_rpr(rPr, black=True, no_underline=True)
        elif low in ("toc 1", "toc 2", "toc 3", "toc 4"):
            force_tnr_rpr(rPr, size_pt=12, bold=(low == "toc 1"), italic=False, black=True, no_underline=True)
        else:
            force_tnr_rpr(rPr, black=True)

    # 2. Xóa toàn bộ đoạn trống thừa (Enter trống giữa 4.1 -> 4.1.1, sau ảnh/bảng, v.v.)
    # Chỉ giữ đoạn có text, drawing/pict/oMath, sectPr, hoặc fldChar/instrText
    removed_empty = 0
    for p in list(doc.paragraphs):
        t = p.text.strip()
        if t:
            continue
        has_special = bool(p._p.xpath(".//w:drawing | .//w:pict | .//m:oMath | ./w:pPr/w:sectPr | .//w:fldChar | .//w:instrText"))
        if has_special:
            continue
        p._p.getparent().remove(p._p)
        removed_empty += 1

    # 3. Xác định mốc vùng sau khi đã dọn đoạn trống
    cam_on_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "LỜI CẢM ƠN"), 0)
    muc_luc_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "MỤC LỤC"), 0)
    mo_dau_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "MỞ ĐẦU"), 0)
    tltk_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "DANH MỤC TÀI LIỆU THAM KHẢO"), len(doc.paragraphs))
    phuluc_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "PHỤ LỤC"), len(doc.paragraphs))

    # 4. Chuẩn hóa toàn bộ đoạn văn trong thân tài liệu (Times New Roman 100%, spacing, indents, headings, equations, captions)
    code_count = 0
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        st = p.style.name if p.style else ""
        # Xóa nền màu (shading) trên mọi đoạn văn bản
        pPr = p._p.find(qn("w:pPr"))
        if pPr is not None:
            for shd in list(pPr.findall(qn("w:shd"))):
                pPr.remove(shd)

        # Vùng Mục lục & Danh mục Bảng/Hình: chỉ đảm bảo Times New Roman 12 pt, đen, không gạch chân
        if muc_luc_idx < i < mo_dau_idx:
            if st == "Heading 1":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(12)
                for r in p.runs:
                    force_run(r, size_pt=14, bold=True, italic=False, no_underline=True)
            else:
                for r in p.runs:
                    force_run(r, size_pt=12, no_underline=True)
            continue

        # Vùng Tài liệu tham khảo (Mẫu 10)
        if tltk_idx < i < phuluc_idx:
            for hl in list(p._p.findall(qn("w:hyperlink"))):
                for ch in list(hl):
                    hl.addprevious(ch)
                p._p.remove(hl)
            is_hdr = t in ("Tiếng Anh:", "Danh mục các Website tham khảo:", "Tiếng Việt:")
            is_url = "http://" in t or "https://" in t
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (is_hdr or is_url) else WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Cm(0) if is_hdr else Cm(0.9)
            p.paragraph_format.first_line_indent = Cm(0) if is_hdr else Cm(-0.9)
            p.paragraph_format.space_before = Pt(8 if is_hdr else 3)
            p.paragraph_format.space_after = Pt(4 if is_hdr else 3)
            p.paragraph_format.line_spacing = 1.15
            for r in p.runs:
                force_run(r, size_pt=12, bold=is_hdr, italic=False, no_underline=True)
            continue

        # Heading 1
        if st == "Heading 1":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(12)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.keep_with_next = True
            if pPr is not None:
                for np in list(pPr.findall(qn("w:numPr"))):
                    pPr.remove(np)
            for r in p.runs:
                force_run(r, size_pt=14, bold=True, italic=False, no_underline=True)
            continue

        # Heading 2 & Heading 3 -> sát lề trái 0 cm, 13 pt Bold
        if st in ("Heading 2", "Heading 3"):
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(8 if st == "Heading 2" else 6)
            p.paragraph_format.space_after = Pt(4 if st == "Heading 2" else 3)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.keep_with_next = True
            if pPr is not None:
                for np in list(pPr.findall(qn("w:numPr"))):
                    pPr.remove(np)
            for r in p.runs:
                force_run(r, size_pt=13, bold=True, italic=False, no_underline=True)
            continue

        # Heading 4 (chú thích Hình/Bảng) -> 11 pt Italic không đậm, căn giữa
        if st == "Heading 4" or re.match(r"^(Hình|Bảng)\s+[0-9A-Z]+\.[0-9]+[a-z]?\s*:", t):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(8)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.keep_with_next = False
            for r in p.runs:
                force_run(r, size_pt=11, bold=False, italic=True, no_underline=True)
            continue

        # Công thức có số hiệu (1.1), (2.3), ... ở cuối dòng
        if re.search(r"\(\d+\.\d+\)\s*$", t) and p._p.xpath(".//w:drawing | .//w:pict | .//m:oMath"):
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)
            for r in p.runs:
                if not r._r.xpath(".//w:drawing | .//w:pict | .//m:oMath"):
                    force_run(r, size_pt=12, bold=False, italic=False, no_underline=True)
            continue

        # Hình ảnh đơn lẻ
        if p._p.xpath(".//w:drawing | .//w:pict") and not t:
            clamp_images(p)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.line_spacing = 1.0
            continue

        # Khối mã / JSON / Protobuf / Cây thư mục -> Times New Roman 10.5 pt, căn trái, nền trắng
        if is_code_paragraph(p):
            code_count += 1
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.1
            for r in p.runs:
                force_run(r, size_pt=10.5, no_underline=True)
            continue

        # Đoạn văn thân bài & danh sách
        has_num = bool(p._p.xpath("./w:pPr/w:numPr"))
        non_empty_runs = [r for r in p.runs if r.text.strip()]
        is_bold_subhdr = bool(non_empty_runs) and all(r.bold for r in non_empty_runs) and bool(p.paragraph_format.keep_with_next)
        if p.alignment not in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT):
            if is_bold_subhdr:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                # Thay ngắt dòng mềm bằng dấu cách để đoạn canh đều không bị giãn chữ (và hai từ không dính vào nhau)
                for br in list(p._p.xpath(".//w:br[not(@w:type) or @w:type='textWrapping']")):
                    space = OxmlElement("w:t")
                    space.set(qn("xml:space"), "preserve")
                    space.text = " "
                    br.addprevious(space)
                    br.getparent().remove(br)
                if not has_num and i >= cam_on_idx and not p._p.xpath(".//w:drawing | .//w:pict | .//m:oMath"):
                    p.paragraph_format.left_indent = Cm(0)
                    p.paragraph_format.first_line_indent = Cm(1.0)
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15
        for r in p.runs:
            force_run(r, size_pt=12)

    # 5. Định dạng đồng nhất 100% toàn bộ bảng dữ liệu (trừ bảng Trang bìa T00)
    styled_tables = 0
    for ti, tbl in enumerate(doc.tables):
        if ti == 0 and len(tbl.rows) == 1 and len(tbl.columns) == 1:
            # Bảng bìa 1x1: chỉ ép font Times New Roman + màu đen, giữ nguyên bố cục bìa
            for p in tbl.cell(0, 0).paragraphs:
                for r in p.runs:
                    force_run(r)
            continue
        fit_and_style_table(tbl)
        styled_tables += 1

    # 6. Ép 100% font Times New Roman trên toàn bộ Header & Footer và mọi phần tử <w:rPr> còn sót
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if hf is None:
                continue
            for p in hf.paragraphs:
                for r in p.runs:
                    force_run(r)

    # Quét tổng toàn bộ body XML (kể cả trong <w:sdt> Mục lục) ép rFonts = Times New Roman
    for rPr in doc.element.body.xpath(".//w:rPr"):
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), FONT)

    stats = {"removed_empty": removed_empty, "styled_tables": styled_tables, "code_blocks": code_count}
    if layout:
        stats.update(apply_layout(doc, cover=cover, header_left=header_left, footer_left=footer_left,
                                  base_dir=Path(base_dir) if base_dir else Path(src).resolve().parent))
    doc.save(str(out))
    return stats


# ---------------------------------------------------------------------------
# Bố cục trang theo QĐ 449: khổ giấy, lề, phân đoạn (section), đánh số trang,
# header/footer và trang bìa phụ (Mẫu 2).
# ---------------------------------------------------------------------------
import copy  # noqa: E402
import json  # noqa: E402

FRONT_HEADINGS = (
    "PHÊ DUYỆT, GIAO NHIỆM VỤ ĐỀ TÀI", "NHIỆM VỤ ĐỒ ÁN TỐT NGHIỆP", "LỜI CẢM ƠN", "LỜI CAM ĐOAN", "MỤC LỤC",
)
SECT_ORDER = ["w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr", "w:type", "w:pgSz", "w:pgMar",
              "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType", "w:cols", "w:formProt", "w:vAlign",
              "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings"]


def _set_sect_child(sectPr, el):
    """Chèn/thay phần tử con của sectPr đúng thứ tự schema (Word từ chối mở file nếu sai thứ tự)."""
    tag = el.tag
    for old in sectPr.findall(tag):
        sectPr.remove(old)
    rank = SECT_ORDER.index(el.tag.replace("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}", "w:"))
    for child in sectPr:
        name = child.tag.replace("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}", "w:")
        if name in SECT_ORDER and SECT_ORDER.index(name) > rank:
            child.addprevious(el)
            return
    sectPr.append(el)


def _page_setup(section):
    section.page_width, section.page_height = Cm(21.0), Cm(29.7)
    section.top_margin = section.bottom_margin = section.right_margin = Cm(2.0)
    section.left_margin = Cm(3.0)
    section.header_distance = section.footer_distance = Cm(1.0)
    section.gutter = Cm(0)


def _new_section_break(before_el, template_sectPr):
    """Chèn một đoạn trống mang sectPr ngay trước before_el: kết thúc section hiện tại, sang trang mới."""
    sectPr = copy.deepcopy(template_sectPr)
    for tag in ("w:headerReference", "w:footerReference", "w:titlePg", "w:pgNumType", "w:pgBorders", "w:vAlign"):
        for el in sectPr.findall(qn(tag)):
            sectPr.remove(el)
    _set_sect_child(sectPr, parse_xml(f'<w:type {nsdecls("w")} w:val="nextPage"/>'))
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    pPr.append(sectPr)
    p.append(pPr)
    before_el.addprevious(p)
    return sectPr


def _field(paragraph, instr, placeholder):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)  # set() tự escape dấu " trong STYLEREF "Heading 1"
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = placeholder
    run.append(text)
    fld.append(run)
    paragraph._p.append(fld)


def _border(paragraph, side):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:{side} w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>'
    ))


def _fill_header_footer(section, header_left, footer_left):
    """Header: trái 'Đồ án tốt nghiệp Đại học', phải tên chương (STYLEREF). Footer: trái tên SV/lớp, phải số trang."""
    for part, left, instr, side in ((section.header, header_left, 'STYLEREF "Heading 1" \\* MERGEFORMAT', "bottom"),
                                    (section.footer, footer_left, "PAGE", "top")):
        part.is_linked_to_previous = False
        p = part.paragraphs[0]
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        tabs = p.paragraph_format.tab_stops
        tabs.clear_all()
        # Style Header/Footer có sẵn tab giữa/phải riêng: phải "clear" chúng, nếu không chữ bên phải sẽ dừng ở giữa trang
        if p.style is not None:
            for t in p.style.paragraph_format.tab_stops:
                tabs.add_tab_stop(t.position, WD_TAB_ALIGNMENT.CLEAR)
        tabs.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
        p.add_run(left or "")
        p.add_run("\t")
        _field(p, instr, "1")
        _border(p, side)
        for r in p._p.xpath(".//w:r"):
            rPr = r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            force_tnr_rpr(rPr, size_pt=11, italic=True)


def cover_title_size(title):
    """Cỡ chữ (pt) cho tên đề tài trên bìa. QĐ 449: Bold, size 16-30 tuỳ theo số chữ của tên đề tài."""
    # Đo từ bản render: vùng chữ 16 cm chứa khoảng 1000 / cỡ_chữ ký tự Times New Roman đậm mỗi dòng
    # (30 pt ≈ 33 ký tự, 16 pt ≈ 63 ký tự); lấy 950 để chừa biên. Tính cả tiền tố 'Đề tài: “' và dấu ”.
    # Chọn cỡ lớn nhất sao cho: tối đa 3 dòng và dòng cuối không lẻ loi (đầy ít nhất 40%).
    length = len(title) + len("Đề tài: “”")
    for size in range(30, 15, -1):
        per_line = 950 / size
        lines = -(-length // per_line)  # làm tròn lên
        last_fill = (length - (lines - 1) * per_line) / per_line
        if lines <= 3 and (lines == 1 or last_fill >= 0.4):
            return size
    return 16


def _cover_par(doc_body_el, text="", size=13, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.CENTER,
               before=0, after=0, runs=None):
    p = OxmlElement("w:p")
    doc_body_el.addprevious(p)
    from docx.text.paragraph import Paragraph
    par = Paragraph(p, None)
    par.alignment = align
    pf = par.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(before), Pt(after), 1.0
    pf.first_line_indent = pf.left_indent = Cm(0)
    for t, b, i in (runs or [(text, bold, italic)]):
        run = par.add_run(t)
        force_tnr_rpr(run._r.get_or_add_rPr(), size_pt=size, bold=b, italic=i)
    return par


def build_cover(doc, first_el, cover, base_dir):
    """Dựng trang bìa phụ theo Mẫu 2 của QĐ 449, chèn trước first_el."""
    title = cover["title"].strip().strip('"“”')
    _cover_par(first_el, cover.get("ministry", "BỘ KHOA HỌC VÀ CÔNG NGHỆ"), size=13)
    _cover_par(first_el, cover.get("institute", "HỌC VIỆN CÔNG NGHỆ BƯU CHÍNH VIỄN THÔNG"), size=14, bold=True)
    _cover_par(first_el, "-" * 30, size=13, after=18)
    logo = cover.get("logo")
    if logo:
        par = _cover_par(first_el, "", after=18)
        par._parent = doc.part  # để add_picture tìm được part
        from docx.text.run import Run
        run = par.add_run()
        logo_path = Path(logo) if Path(logo).is_absolute() else base_dir / logo
        inline = doc.part.new_pic_inline(str(logo_path), Cm(3.5), None)
        run._r.add_drawing(inline)
    else:
        _cover_par(first_el, "", after=60)
    _cover_par(first_el, "ĐỒ ÁN", size=36, bold=True, before=12)
    _cover_par(first_el, "TỐT NGHIỆP ĐẠI HỌC", size=36, bold=True, after=48)
    size = cover_title_size(title)
    _cover_par(first_el, size=size, after=60, runs=[("Đề tài: ", True, True), (f"“{title}”", True, False)])
    left = WD_ALIGN_PARAGRAPH.LEFT
    sup = _cover_par(first_el, size=13, align=left, after=6,
                     runs=[("Giáo viên hướng dẫn\t: ", True, False), (cover.get("supervisor", "").upper(), True, False)])
    students = cover.get("students", [])
    label = "Nhóm sinh viên thực hiện" if len(students) > 1 else "Sinh viên thực hiện"
    grp = _cover_par(first_el, size=13, align=left, after=6, runs=[(f"{label}:", True, False)])
    rows = [sup, grp]
    for st in students:
        rows.append(_cover_par(first_el, size=13, align=left, after=4,
                               runs=[(f"Mã SV: {st.get('id', '')}\tHọ và tên: {st.get('name', '')}", False, False)]))
    if cover.get("class"):
        rows.append(_cover_par(first_el, size=13, align=left, runs=[(f"Lớp: {cover['class']}", False, False)]))
    for par in rows:
        par.paragraph_format.left_indent = Cm(1.5)
        par.paragraph_format.tab_stops.add_tab_stop(Cm(8.0))
    year = cover.get("year", "")
    _cover_par(first_el, f"{cover.get('city', 'HÀ NỘI')}, NĂM {year}".upper(), size=13, bold=True, before=150)


def apply_layout(doc, cover=None, header_left="Đồ án tốt nghiệp Đại học", footer_left="", base_dir=Path(".")):
    """Khổ A4, lề QĐ 449, tách section: [bìa] | [i, ii, iii...] | [1, 2, 3... từ MỞ ĐẦU]."""
    body = doc.element.body
    final_sectPr = body.find(qn("w:sectPr"))
    stats = {"dropped_landscape": 0}
    # Gỡ các section break cũ để dựng lại bố cục thống nhất
    for sp in body.xpath("./w:p/w:pPr/w:sectPr"):
        if sp.find(qn("w:pgSz")) is not None and sp.find(qn("w:pgSz")).get(qn("w:orient")) == "landscape":
            stats["dropped_landscape"] += 1
        sp.getparent().remove(sp)

    paras = doc.paragraphs
    front = next((p for p in paras if p.text.strip().upper() in FRONT_HEADINGS), None)
    main = next((p for p in paras if p.text.strip().upper() == "MỞ ĐẦU"), None) or \
        next((p for p in paras if re.match(r"^CHƯƠNG\s*1\b", p.text.strip().upper())), None)

    if cover:
        anchor = front._p if front is not None else body[0]
        for el in list(body):
            if el is anchor:
                break
            if el.tag != qn("w:sectPr"):
                body.remove(el)
        build_cover(doc, anchor, cover, base_dir)

    has_cover = front is not None and front._p is not body[0]
    if has_cover:
        cover_sect = _new_section_break(front._p, final_sectPr)
        _set_sect_child(cover_sect, parse_xml(
            f'<w:pgBorders {nsdecls("w")} w:offsetFrom="text">'
            + "".join(f'<w:{s} w:val="single" w:sz="12" w:space="10" w:color="000000"/>' for s in ("top", "left", "bottom", "right"))
            + "</w:pgBorders>"))
    if front is not None and main is not None:
        front_sect = _new_section_break(main._p, final_sectPr)
        _set_sect_child(front_sect, parse_xml(f'<w:pgNumType {nsdecls("w")} w:fmt="lowerRoman" w:start="1"/>'))
    _set_sect_child(final_sectPr, parse_xml(f'<w:pgNumType {nsdecls("w")} w:fmt="decimal" w:start="1"/>'))

    # Mỗi chương / phần lớn bắt đầu ở trang mới
    for p in doc.paragraphs:
        if p.style is not None and p.style.name == "Heading 1":
            p.paragraph_format.page_break_before = True

    sections = list(doc.sections)
    for s in sections:
        _page_setup(s)
    first_numbered = 1 if has_cover else 0
    if has_cover:
        for part in (sections[0].header, sections[0].footer):
            part.is_linked_to_previous = True
    if first_numbered < len(sections):
        _fill_header_footer(sections[first_numbered], header_left, footer_left)
        for s in sections[first_numbered + 1:]:
            s.header.is_linked_to_previous = True
            s.footer.is_linked_to_previous = True
    stats["sections"] = len(sections)
    return stats


def parse_args(argv=None):
    ap = argparse.ArgumentParser(
        prog="ptit_docx_format",
        description="Chuẩn hoá định dạng báo cáo .docx theo QĐ 449 (PTIT): font, cỡ chữ, heading, bảng, hình, tài liệu tham khảo.",
    )
    ap.add_argument("input", type=Path, help="file .docx đầu vào")
    ap.add_argument("-o", "--output", type=Path, help="file .docx đầu ra (mặc định: <tên>_formatted.docx)")
    ap.add_argument("--code-prefix", action="append", default=[], metavar="PREFIX",
                    help="thêm tiền tố để nhận diện đoạn mã (dùng nhiều lần được)")
    ap.add_argument("--cover", type=Path, metavar="FILE.json",
                    help="dựng lại trang bìa phụ theo Mẫu 2 từ file JSON (xem examples/cover.json)")
    ap.add_argument("--footer", default=None, metavar="TEXT",
                    help='chữ bên trái footer, ví dụ "Nguyễn Văn A, D20CNPM01" (mặc định lấy từ --cover)')
    ap.add_argument("--header", default="Đồ án tốt nghiệp Đại học", metavar="TEXT", help="chữ bên trái header")
    ap.add_argument("--no-layout", action="store_true",
                    help="chỉ chuẩn hoá chữ/bảng/hình, không đụng khổ giấy, phân trang, header/footer")
    ap.add_argument("-V", "--version", action="version", version=f"%(prog)s {__version__}")
    return ap.parse_args(argv)


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")  # console Windows (cp1258) không in được tiếng Việt
    args = parse_args(argv)
    if not args.input.is_file():
        sys.exit(f"Không tìm thấy file: {args.input}")
    if args.input.suffix.lower() != ".docx":
        sys.exit("Chỉ hỗ trợ file .docx (hãy lưu lại file .doc dưới dạng .docx trước).")
    out = args.output or args.input.with_name(f"{args.input.stem}_formatted.docx")
    if out.resolve() == args.input.resolve():
        sys.exit("File đầu ra phải khác file đầu vào để không ghi đè bản gốc.")
    out.parent.mkdir(parents=True, exist_ok=True)
    CODE_PREFIXES.extend(args.code_prefix)
    cover = None
    if args.cover:
        cover = json.loads(args.cover.read_text(encoding="utf-8"))
    footer = args.footer
    if footer is None and cover:
        names = ", ".join(s.get("name", "") for s in cover.get("students", []))
        footer = ", ".join(x for x in (names, cover.get("class", "")) if x)
    stats = format_document(args.input, out, layout=not args.no_layout, cover=cover, header_left=args.header,
                            footer_left=footer or "", base_dir=args.cover.resolve().parent if args.cover else None)
    print(f"✔ Đã lưu: {out}")
    print(f"  • Xoá {stats['removed_empty']} đoạn trống thừa")
    print(f"  • Chuẩn hoá {stats['styled_tables']} bảng")
    print(f"  • Nhận diện {stats['code_blocks']} đoạn mã")
    if "sections" in stats:
        print(f"  • Dựng {stats['sections']} phần trang (bìa / i, ii, iii / 1, 2, 3), header, footer, số trang")
    if stats.get("dropped_landscape"):
        print(f"  ⚠ Đã gỡ {stats['dropped_landscape']} section ngang (landscape), hãy kiểm tra lại các trang đó")


if __name__ == "__main__":
    main()
