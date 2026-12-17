Cách hoạt động

1. Tool đọc cột "Mã số thuế" của sheet CUONG CHE THUE trong file Excel (31 MST trong file mẫu).
2. Tool mở Chromium có giao diện bằng Playwright và vào trang tra cứu.
3. Với mỗi MST, tool tự điền MST và dùng model ONNX để nhận dạng CAPTCHA. Nếu model không tải được, OCR không trích xuất được ký tự, hoặc bật `--manual-captcha`, tool sẽ hỏi nhập mã ở terminal.
4. Sau đó tool bấm "Tìm kiếm", đọc bảng kết quả (có xử lý nhiều trang) và chụp ảnh màn hình.
5. Kết quả ghi ra Excel đúng 15 cột của sheet mẫu, gồm "Ảnh tham chiếu" (link tới ảnh chụp) và "Cập nhật lúc".
6. Nếu MST không có quyết định cưỡng chế, cột "Trạng thái QĐCC" ghi "Không có QĐ cưỡng chế".

Cách chạy

```bash
pip install -r requirements.txt
playwright install chromium
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx
# thử nhanh 2 MST: thêm --limit 2
# tra cứu đồng thời 3 MST: thêm --workers 3
# dùng nhập tay: thêm --manual-captcha
```

`--workers` mặc định là `1`. Khi đặt lớn hơn 1, mỗi worker chạy một phiên Chromium riêng để tương thích với Playwright Sync API; các prompt CAPTCHA thủ công được hỏi lần lượt. Nên tăng từ từ và chỉ chạy số lượng phù hợp với khả năng máy tính/website.

Model OCR nằm trong `model/captcha.onnx`, với kích thước ảnh và bảng ký tự đọc từ `model/model_config.json`. OCR tự động điền kết quả nhận dạng; nếu website từ chối captcha, chọn `r` để tải mã mới và thử lại hoặc `s` để bỏ qua MST.
