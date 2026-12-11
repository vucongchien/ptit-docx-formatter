# Đóng góp

Cảm ơn bạn đã muốn giúp tool tốt hơn! 🙌

## Báo lỗi

1. Kiểm tra [issue](https://github.com/vucongchien/ptit-docx-formatter/issues) xem đã có ai báo chưa.
2. Tạo một file `.docx` **nhỏ, không chứa thông tin cá nhân** tái hiện được lỗi. Đừng đính kèm báo cáo thật.
3. Mô tả: bạn chạy lệnh gì, mong đợi gì, và thực tế ra sao (ảnh chụp càng tốt).

## Gửi pull request

```bash
git clone https://github.com/vucongchien/ptit-docx-formatter.git
cd ptit-docx-formatter
python -m venv .venv && . .venv/bin/activate     # Windows: .venv\Scripts\activate
pip install -e ".[dev]"
pytest -q
```

- Mỗi thay đổi về định dạng nên kèm một test trong `tests/`.
- Nếu thay đổi ảnh hưởng đến file ví dụ, chạy lại `python examples/make_sample.py` rồi `ptit-docx-format examples/input/bao_cao_mau.docx --cover examples/cover.json -o examples/output/bao_cao_mau_formatted.docx` và cập nhật số liệu trong `tests/test_examples.py`.
- Ghi thay đổi vào `CHANGELOG.md` ở mục `[Unreleased]`.

## Trường khác quy định khác?

Các thông số (cỡ chữ, lề, khoảng cách) nằm ở đầu từng nhánh xử lý trong `format_document()`. Nếu bạn muốn hỗ trợ quy chuẩn của trường khác, hãy mở issue để bàn cách tách thành cấu hình trước khi code.
