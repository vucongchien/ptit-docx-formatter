# Changelog

Định dạng theo [Keep a Changelog](https://keepachangelog.com/vi/1.1.0/), phiên bản theo [SemVer](https://semver.org/lang/vi/).

## [1.1.0] - 2026-12-11

### Thêm
- Bố cục trang theo QĐ 449: A4, lề 2/2/3/2 cm, header/footer cách mép 1 cm.
- Tự tách section: bìa (có khung viền, không số trang), phần đầu đánh số i, ii, iii, từ Mở đầu đánh số 1, 2, 3.
- Header (`Đồ án tốt nghiệp Đại học` | tên chương tự cập nhật) và footer (tên sinh viên, lớp | số trang).
- Mỗi Heading 1 bắt đầu ở trang mới.
- `--cover FILE.json`: dựng trang bìa phụ theo Mẫu 2. Thêm `--header`, `--footer`, `--no-layout`.

## [1.0.0] - 2026-12-11

### Thêm
- Công cụ dòng lệnh `ptit-docx-format` chuẩn hoá báo cáo `.docx` theo QĐ 449: font, cỡ chữ, heading, chú thích, bảng, hình, đoạn mã, tài liệu tham khảo.
- Tuỳ chọn `--code-prefix` để tự khai báo cách nhận diện đoạn mã.
- Ví dụ đầu vào/đầu ra trong `examples/` và ảnh so sánh trước/sau.
- Cài bằng `pip`, CI chạy test trên Ubuntu và Windows.

### Sửa
- Ngắt dòng mềm được thay bằng dấu cách thay vì xoá hẳn, tránh hai từ dính vào nhau.
