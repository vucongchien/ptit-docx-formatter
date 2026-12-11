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

__version__ = "1.0.0"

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


def format_document(src, out):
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

    doc.save(str(out))
    return {"removed_empty": removed_empty, "styled_tables": styled_tables, "code_blocks": code_count}


def parse_args(argv=None):
    ap = argparse.ArgumentParser(
        prog="ptit_docx_format",
        description="Chuẩn hoá định dạng báo cáo .docx theo QĐ 449 (PTIT): font, cỡ chữ, heading, bảng, hình, tài liệu tham khảo.",
    )
    ap.add_argument("input", type=Path, help="file .docx đầu vào")
    ap.add_argument("-o", "--output", type=Path, help="file .docx đầu ra (mặc định: <tên>_formatted.docx)")
    ap.add_argument("--code-prefix", action="append", default=[], metavar="PREFIX",
                    help="thêm tiền tố để nhận diện đoạn mã (dùng nhiều lần được)")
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
    stats = format_document(args.input, out)
    print(f"✔ Đã lưu: {out}")
    print(f"  • Xoá {stats['removed_empty']} đoạn trống thừa")
    print(f"  • Chuẩn hoá {stats['styled_tables']} bảng")
    print(f"  • Nhận diện {stats['code_blocks']} đoạn mã")


if __name__ == "__main__":
    main()
