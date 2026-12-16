# Tài liệu hệ thống tra cứu quyết định cưỡng chế thuế

## 1. Mục đích

Công cụ đọc danh sách mã số thuế (MST) từ workbook Excel, tra cứu quyết định cưỡng chế nợ thuế trên cổng Tổng cục Thuế, lưu ảnh tham chiếu và xuất kết quả thành workbook Excel. Công cụ chạy cục bộ trên máy người dùng bằng Python và Chromium do Playwright điều khiển.

## 2. Thành phần

| Thành phần | Vai trò |
|---|---|
| `gdt_cuongche.py` | Điều phối nhập Excel, tra cứu web, phân tích HTML, ghi checkpoint và xuất báo cáo. |
| `sample_import.xlsx` | Workbook mẫu; sheet `CUONG CHE THUE` có cột `Mã số thuế` ở hàng tiêu đề. |
| `model/captcha.onnx` | Model OCR CAPTCHA chạy trên CPU. |
| `model/model_config.json` | Kích thước ảnh và bộ ký tự model nhận dạng. |
| `progress.json` | Kết quả checkpoint theo MST để lần chạy sau bỏ qua MST đã hoàn tất. |
| `screenshots/` | Ảnh CAPTCHA tạm và ảnh chụp trang kết quả. |
| `ket_qua_cuong_che.xlsx` | Báo cáo đầu ra; có 15 cột kết quả. |

## 3. Luồng xử lý

1. Đọc cột `Mã số thuế` trong sheet được chọn; bỏ giá trị rỗng và MST trùng.
2. Đọc `progress.json` và chỉ xếp các MST chưa có checkpoint vào danh sách tra cứu.
3. Nạp model OCR nếu không bật `--manual-captcha`, mở một phiên Chromium có giao diện và một tab.
4. Với từng MST, mở trang tra cứu, nhận dạng CAPTCHA bằng OCR hoặc yêu cầu nhập tay, gửi biểu mẫu và phân tích bảng kết quả. Nếu có nhiều trang, chương trình lấy tiếp các trang đó.
5. Chụp ảnh tham chiếu, ghi kết quả của MST vào `progress.json` và tạo/cập nhật workbook đầu ra.
6. Khi dừng bằng Ctrl+C, chương trình vẫn ghi workbook từ các checkpoint đã có. Chạy lại cùng lệnh để tiếp tục các MST chưa hoàn thành.

## 4. Cài đặt và chạy

Yêu cầu Python tương thích với các gói trong `requirements.txt` và kết nối mạng tới cổng tra cứu.

```powershell
pip install -r requirements.txt
playwright install chromium
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx
```

Tuỳ chọn thường dùng:

```powershell
# Chạy thử một số MST đầu danh sách
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --limit 2

# Luôn nhập CAPTCHA thủ công
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --manual-captcha

# Chọn sheet, thư mục ảnh hoặc file checkpoint khác
python gdt_cuongche.py --input danh_sach.xlsx --sheet "CUONG CHE THUE" --output ket_qua.xlsx --shots screenshots --progress progress.json
```

Các đường dẫn mặc định là tương đối với thư mục hiện hành khi chạy lệnh. Hãy chạy từ thư mục dự án hoặc truyền đường dẫn rõ ràng.

## 5. Dữ liệu đầu vào và đầu ra

- Sheet đầu vào mặc định: `CUONG CHE THUE`.
- Dòng 1 phải có tiêu đề chứa `Mã số thuế` (không phân biệt chữ hoa/thường); dữ liệu bắt đầu từ dòng 2.
- MST được chuyển thành chuỗi, giá trị trùng lặp bị loại.
- Workbook đầu ra ghi 15 trường, từ `STT`, `Mã số thuế`, thông tin quyết định, trạng thái, ảnh tham chiếu đến thời điểm cập nhật.
- Ảnh tham chiếu trong Excel trỏ tới file ảnh được lưu trong `screenshots/`.
- `progress.json` là checkpoint làm việc, không phải bản báo cáo thay thế cho Excel. Nếu cần tra cứu lại toàn bộ, hãy lưu bản sao kết quả/checkpoint trước rồi chủ động di chuyển hoặc đổi tên checkpoint cũ.

## 6. Hiệu suất và mô hình worker

Cấu hình hiện tại xử lý MST **tuần tự** trong một tiến trình Python, sử dụng một Chromium browser context và một tab. Mỗi lệnh chạy chương trình thường tạo một tiến trình Python; không có cơ chế tự tạo một worker riêng cho từng MST. Các hàm OCR và đọc HTML chạy trong tiến trình đó. Chromium có thể tạo các tiến trình con nội bộ, nhưng điều đó không biến mỗi MST thành một worker độc lập.

Các bước tiết kiệm thời gian an toàn trong cấu hình hiện tại:

- Dùng checkpoint để tiếp tục sau gián đoạn thay vì tra lại MST đã xong.
- Dùng `--limit` để kiểm tra quy trình trên một nhóm nhỏ trước khi chạy toàn bộ.
- Giữ nguyên một lượt chạy ổn định; CAPTCHA và thời gian phản hồi của website thường chiếm phần đáng kể của tổng thời gian.
- Nếu OCR không nạp được, cài các phụ thuộc từ `requirements.txt`; việc nhập CAPTCHA thủ công làm tăng thời gian thao tác.
- Chỉ tăng tốc song song sau khi đã thiết kế lưu checkpoint/ảnh đầu ra riêng cho mỗi worker và kiểm tra giới hạn, điều khoản sử dụng cũng như độ ổn định của website. Chạy nhiều bản sao hiện tại cùng lúc có thể ghi đè `progress.json`/Excel, trùng tra cứu và tạo tải không cần thiết.

## 7. CAPTCHA và trạng thái tra cứu

- OCR có thể thử tối đa hai lần trước khi chuyển sang nhập tay.
- Tại dấu nhắc CAPTCHA, nhấn Enter khi để trống sẽ bỏ qua MST đó; MST bị bỏ qua không được checkpoint và có thể được xử lý ở lần chạy tiếp theo.
- Khi web không trả bảng, chương trình cho phép chọn `r` để nhập CAPTCHA lại, `n` để đánh dấu không có quyết định hoặc `s` để bỏ qua. Chỉ chọn `n` khi đã xác nhận nội dung web thể hiện không có dữ liệu; nếu lỗi CAPTCHA/mạng, hãy thử lại hoặc bỏ qua.
- Một số lỗi mạng/timeout được in ra và MST tương ứng không checkpoint; lần chạy sau sẽ thử lại.

## 8. Khắc phục sự cố

| Triệu chứng | Cách xử lý |
|---|---|
| Không tìm thấy sheet | Kiểm tra chính tả tên sheet hoặc truyền `--sheet`. |
| Không tìm thấy cột MST | Đảm bảo hàng 1 có tiêu đề `Mã số thuế`. |
| Không mở được Chromium | Chạy `playwright install chromium` trong đúng môi trường Python. |
| OCR không nạp được | Kiểm tra các gói trong `requirements.txt` và hai file trong `model/`; có thể dùng `--manual-captcha`. |
| CAPTCHA bị từ chối | Tải/nhập mã mới theo hướng dẫn hiện trên terminal. |
| Chạy lại nhưng một số MST chưa có kết quả | Các MST lỗi hoặc bị bỏ qua không có checkpoint; chạy lại cùng lệnh. |
| Excel không cập nhật được | Đóng workbook đang mở trong Excel rồi chạy lại; kiểm tra quyền ghi thư mục. |

## 9. Giới hạn và vận hành

- Công cụ phụ thuộc giao diện và cấu trúc HTML hiện thời của trang GDT; thay đổi phía website có thể làm bộ chọn hoặc phân tích kết quả cần cập nhật.
- CAPTCHA có thể cần người dùng can thiệp; đây không phải dịch vụ chạy nền hoàn toàn tự động.
- Nên giữ workbook đầu vào gốc và sao lưu `progress.json`, workbook kết quả cùng ảnh tham chiếu nếu cần lưu hồ sơ.
- Tránh chạy đồng thời nhiều phiên trên cùng các file đầu ra.
