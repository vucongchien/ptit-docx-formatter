<div align="center">

# 📄 ptit-docx-formatter

**Một lệnh để báo cáo đồ án của bạn đúng chuẩn QĐ 449, khỏi ngồi chỉnh font từng trang.**

[![CI](https://github.com/vucongchien/ptit-docx-formatter/actions/workflows/ci.yml/badge.svg)](https://github.com/vucongchien/ptit-docx-formatter/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/python-3.10%2B-blue?logo=python&logoColor=white)
![python-docx](https://img.shields.io/badge/built%20with-python--docx-2b5797)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

</div>

---

Sắp nộp ĐATN mà báo cáo thì chỗ Arial, chỗ Calibri, bảng lệch lề, ảnh tràn trang, heading đứa đậm đứa không, và mỗi lần dán code từ IDE vào lại thêm một màu nền lạ?

`ptit-docx-formatter` đọc file `.docx` của bạn và **chuẩn hoá toàn bộ** theo quy định trình bày quyển ĐATN (QĐ 449) của Học viện Công nghệ Bưu chính Viễn thông. Chỉ mất vài giây và không đụng vào nội dung.

```console
$ python ptit_docx_format.py bao_cao.docx
✔ Đã lưu: bao_cao_formatted.docx
  • Xoá 23 đoạn trống thừa
  • Chuẩn hoá 45 bảng
  • Nhận diện 37 đoạn mã
```

## ✨ Nó làm gì

| Thành phần | Kết quả sau khi chạy |
|---|---|
| **Font** | 100% Times New Roman, kể cả style, header/footer, mục lục, chữ trong bảng |
| **Thân bài** | 12 pt, căn đều hai bên, thụt đầu dòng 1 cm, giãn dòng 1.15, chữ đen |
| **Heading 1** (Chương) | 14 pt, đậm, căn giữa, bỏ đánh số tự động thừa |
| **Heading 2, 3** | 13 pt, đậm, sát lề trái, luôn dính với đoạn kế tiếp |
| **Chú thích hình/bảng** | `Hình 2.1: …`, `Bảng 3.4: …` thành 11 pt nghiêng, căn giữa |
| **Bảng** | Vừa khít lề 16 cm, viền đen đủ 6 cạnh, nền trắng, hàng tiêu đề đậm và **tự lặp khi sang trang**, không bị cắt ngang hàng |
| **Hình ảnh** | Căn giữa, tự thu nhỏ nếu rộng hơn 15.5 cm (giữ tỉ lệ) |
| **Công thức** | Dòng có số hiệu `(2.1)` được đặt tab phải sát lề |
| **Đoạn mã / JSON / cây thư mục** | Tự nhận diện, 10.5 pt, căn trái, bỏ nền màu |
| **Tài liệu tham khảo** | Thụt treo 0.9 cm, gỡ hyperlink xanh gạch chân, căn đều |
| **Rác định dạng** | Xoá đoạn trống thừa, ngắt dòng mềm, shading, màu chữ lạ |

> 🛡️ **An toàn:** tool không bao giờ ghi đè file gốc. Kết quả luôn là một file mới.

## 🚀 Bắt đầu

Cần Python 3.10 trở lên.

```bash
git clone https://github.com/vucongchien/ptit-docx-formatter.git
cd ptit-docx-formatter
pip install -r requirements.txt

python ptit_docx_format.py duong/dan/bao_cao.docx                 # -> bao_cao_formatted.docx
python ptit_docx_format.py bao_cao.docx -o bao_cao_nop.docx       # tự đặt tên đầu ra
```

Nếu bạn đang có file `.doc` (Word 97–2003), mở trong Word và *Save As* `.docx` trước.

### Tuỳ chọn

| Cờ | Ý nghĩa |
|---|---|
| `-o, --output FILE` | File đầu ra (mặc định `<tên>_formatted.docx`) |
| `--code-prefix PREFIX` | Thêm tiền tố để nhận diện đoạn mã, dùng nhiều lần được. VD: `--code-prefix "my-app/" --code-prefix "kubectl "` |
| `-V, --version` | In phiên bản |

## 🧠 Tool nhận diện các vùng như thế nào?

Tool dựa vào **style** của Word và một vài mốc văn bản chuẩn của báo cáo:

- **Heading 1/2/3/4**: dùng đúng style `Heading n` của Word. Nếu bạn đang tô đậm tay cho tiêu đề, hãy đổi sang style Heading trước (mục lục tự động cũng cần thế).
- **Mục lục, danh mục bảng/hình**: vùng nằm giữa `MỤC LỤC` và `MỞ ĐẦU`. Tool chỉ ép font, giữ nguyên bố cục.
- **Tài liệu tham khảo**: vùng giữa `DANH MỤC TÀI LIỆU THAM KHẢO` và `PHỤ LỤC`.
- **Trang bìa**: nếu bìa là một bảng 1×1 đầu tài liệu, tool chỉ đổi font, không đụng bố cục.
- **Đoạn mã**: dòng bắt đầu bằng từ khoá/ký hiệu quen thuộc (`package`, `import`, `{`, `$ `…), dòng dạng `"key": value`, cây thư mục (`├──`), hoặc toàn bộ chữ đang ở font monospace (Consolas, Courier New…).

## 📌 Sau khi chạy

1. Mở file kết quả trong Word, nhấn **Ctrl + A rồi F9** để cập nhật mục lục và số trang.
2. Lướt nhanh qua các bảng lớn và trang bìa. Tool làm phần lớn việc, phần còn lại vẫn cần mắt người.
3. Xuất PDF và nộp. 🎓

## 🤝 Đóng góp

Quy định của trường bạn khác một chút? Gặp file chạy ra không như ý? Rất hoan nghênh issue và pull request.

```bash
pip install -r requirements-dev.txt
pytest -q
```

Khi báo lỗi, đừng gửi kèm báo cáo thật nếu có thông tin cá nhân. Một file `.docx` nhỏ tái hiện lỗi là đủ.

## 📜 Giấy phép

[MIT](LICENSE). Dùng thoải mái cho đồ án của bạn và bạn bè.

<div align="center">

Nếu tool giúp bạn tiết kiệm một buổi tối chỉnh format, hãy tặng repo một ⭐ để nhiều bạn khác tìm thấy nhé!

</div>
