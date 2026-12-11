<div align="center">

# 📄 ptit-docx-formatter

**Chuẩn hoá báo cáo đồ án `.docx` theo QĐ 449 của PTIT chỉ với một lệnh.**

[![CI](https://github.com/vucongchien/ptit-docx-formatter/actions/workflows/ci.yml/badge.svg)](https://github.com/vucongchien/ptit-docx-formatter/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/vucongchien/ptit-docx-formatter)](https://github.com/vucongchien/ptit-docx-formatter/releases)
![Python](https://img.shields.io/badge/python-3.10%2B-blue?logo=python&logoColor=white)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

[Ví dụ](#-ví-dụ) · [Cài đặt](#-cài-đặt) · [Cách dùng](#-cách-dùng) · [Quy tắc định dạng](#-quy-tắc-định-dạng) · [Đóng góp](CONTRIBUTING.md)

</div>

---

Báo cáo ghép từ nhiều nguồn thường có đủ thứ lỗi: chỗ Arial, chỗ Calibri, heading màu xanh, bảng lệch lề, code dán từ IDE kèm nền xám, link tài liệu tham khảo vẫn còn gạch chân xanh. Sửa tay từng trang mất cả buổi tối.

`ptit-docx-formatter` đọc file `.docx`, áp lại toàn bộ quy tắc trình bày quyển ĐATN theo QĐ 449 của Học viện Công nghệ Bưu chính Viễn thông và ghi ra **một file mới**. Nội dung không bị thay đổi, file gốc không bị ghi đè.

## 👀 Ví dụ

File mẫu đi kèm repo, nội dung hoàn toàn giả lập:

- Đầu vào: [`examples/input/bao_cao_mau.docx`](examples/input/bao_cao_mau.docx)
- Đầu ra: [`examples/output/bao_cao_mau_formatted.docx`](examples/output/bao_cao_mau_formatted.docx)

```console
$ ptit-docx-format examples/input/bao_cao_mau.docx -o examples/output/bao_cao_mau_formatted.docx
✔ Đã lưu: examples/output/bao_cao_mau_formatted.docx
  • Xoá 3 đoạn trống thừa
  • Chuẩn hoá 1 bảng
  • Nhận diện 9 đoạn mã
```

**Trang bìa, lời cảm ơn, mục lục, chương mở đầu**

![So sánh trước và sau: trang 1](docs/images/compare-1.png)

**Hình, bảng, đoạn mã, tài liệu tham khảo**

![So sánh trước và sau: trang 2](docs/images/compare-2.png)

Những gì đã thay đổi trong ví dụ:

| Trước | Sau |
|---|---|
| Arial, Calibri, Verdana, Consolas trộn lẫn | Times New Roman toàn bộ |
| Heading màu xanh, cỡ chữ tuỳ ý | Chương 14 pt đậm căn giữa, mục 13 pt đậm sát lề, chữ đen |
| Chữ đỏ, nền vàng, nền xám dán từ web/IDE | Chữ đen, không nền |
| Đoạn trống thừa sau tiêu đề chương | Đã xoá |
| Ngắt dòng mềm giữa câu | Thay bằng dấu cách, đoạn canh đều |
| Chú thích `Hình 1.1` đậm căn trái | 11 pt nghiêng căn giữa |
| Bảng theo style Word, viền xanh, nền xen kẽ | Viền đen, nền trắng, vừa khít lề, tiêu đề đậm căn giữa |
| Ảnh rộng 19 cm, tràn lề | Thu về 15.5 cm, căn giữa |
| Link tài liệu tham khảo xanh, gạch chân | Văn bản thường, thụt treo 0.9 cm |

## 📦 Cài đặt

Cần Python 3.10 trở lên.

```bash
pip install git+https://github.com/vucongchien/ptit-docx-formatter.git
```

Hoặc chạy trực tiếp từ mã nguồn:

```bash
git clone https://github.com/vucongchien/ptit-docx-formatter.git
cd ptit-docx-formatter
pip install -r requirements.txt
python ptit_docx_format.py bao_cao.docx
```

## 🚀 Cách dùng

```bash
ptit-docx-format bao_cao.docx                       # tạo bao_cao_formatted.docx cạnh file gốc
ptit-docx-format bao_cao.docx -o nop/bao_cao.docx   # tự đặt đường dẫn đầu ra
ptit-docx-format bao_cao.docx --code-prefix "kubectl " --code-prefix "my-app/"
```

| Tuỳ chọn | Ý nghĩa |
|---|---|
| `-o, --output FILE` | File đầu ra. Mặc định là `<tên>_formatted.docx`. Không được trùng file đầu vào. |
| `--code-prefix PREFIX` | Thêm tiền tố để nhận diện đoạn mã. Dùng được nhiều lần. |
| `-V, --version` | In phiên bản. |

Dùng trong Python:

```python
from ptit_docx_format import format_document

stats = format_document("bao_cao.docx", "bao_cao_formatted.docx")
print(stats)  # {'removed_empty': 3, 'styled_tables': 1, 'code_blocks': 9}
```

File `.doc` (Word 97–2003) cần được mở trong Word và lưu lại thành `.docx` trước.

### Sau khi chạy

1. Mở file kết quả trong Word, nhấn **Ctrl + A** rồi **F9** để cập nhật mục lục và số trang.
2. Xem lại trang bìa và các bảng lớn.
3. Xuất PDF.

## 📐 Quy tắc định dạng

| Thành phần | Quy tắc |
|---|---|
| Font | Times New Roman cho mọi style, đoạn văn, bảng, header/footer, mục lục |
| Thân bài | 12 pt, căn đều, thụt đầu dòng 1 cm, giãn dòng 1.15, cách đoạn 3 pt |
| Heading 1 (chương, lời cảm ơn, phụ lục…) | 14 pt, đậm, căn giữa, bỏ đánh số tự động |
| Heading 2, 3 | 13 pt, đậm, sát lề trái, dính với đoạn kế tiếp |
| Chú thích `Hình x.y:` / `Bảng x.y:` | 11 pt, nghiêng, căn giữa |
| Bảng | Rộng đúng 16 cm, viền đen 6 cạnh, nền trắng, chữ 10 pt; hàng tiêu đề đậm, căn giữa, lặp lại khi sang trang; không cắt ngang một hàng |
| Hình | Căn giữa, rộng tối đa 15.5 cm (giữ tỉ lệ) |
| Công thức có số hiệu `(x.y)` | Tab phải sát lề 16 cm |
| Đoạn mã, JSON, cây thư mục | 10.5 pt, căn trái, thụt 0.5 cm, bỏ nền |
| Tài liệu tham khảo | 12 pt, thụt treo 0.9 cm, gỡ hyperlink |
| Trang bìa (bảng 1×1 đầu tài liệu) | Chỉ đổi font, giữ bố cục |

### Tool nhận diện các vùng thế nào

- **Tiêu đề**: theo style `Heading 1/2/3/4` của Word. Tiêu đề tô đậm bằng tay sẽ bị coi là đoạn thường. Hãy đổi sang style Heading, mục lục tự động cũng cần như vậy.
- **Mục lục, danh mục bảng/hình**: phần nằm giữa đoạn `MỤC LỤC` và `MỞ ĐẦU`. Tool chỉ đổi font, không đụng bố cục.
- **Tài liệu tham khảo**: phần giữa `DANH MỤC TÀI LIỆU THAM KHẢO` và `PHỤ LỤC`. Các dòng `Tiếng Việt:`, `Tiếng Anh:`, `Danh mục các Website tham khảo:` được coi là tiêu đề nhóm.
- **Đoạn mã**: dòng bắt đầu bằng từ khoá hoặc ký hiệu quen thuộc (`import`, `package`, `{`, `$ `…), dòng dạng `"key": value`, dòng có ký tự cây thư mục (`├──`), hoặc đoạn mà toàn bộ chữ dùng font monospace (Consolas, Courier New…).

### Giới hạn

- Tool không sửa lề trang, khổ giấy, header/footer hay đánh số trang. Những thứ này nên đặt sẵn trong file mẫu của khoa.
- Nội dung trong text box và shape không được xử lý.
- Quy tắc nhận diện đoạn mã là heuristic. Nếu một đoạn văn bị nhận nhầm hoặc bỏ sót, hãy [mở issue](https://github.com/vucongchien/ptit-docx-formatter/issues/new/choose) kèm file tái hiện nhỏ.

## 🤝 Đóng góp

Issue và pull request đều được hoan nghênh. Xem [CONTRIBUTING.md](CONTRIBUTING.md).

```bash
pip install -e ".[dev]"
pytest -q
```

## 📜 Giấy phép

[MIT](LICENSE)

<div align="center">

Nếu tool giúp bạn tiết kiệm một buổi tối chỉnh format, hãy tặng repo một ⭐ để các bạn khác cũng tìm thấy.

</div>
