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
3. Xác định cấu hình chạy (số worker, số lần retry OCR) từ tham số dòng lệnh hoặc hỏi người dùng lúc khởi động (mục 4.1), nạp model OCR (không nạp được thì dừng chương trình), rồi mở phiên Chromium có giao diện. Mỗi worker dùng phiên trình duyệt riêng.
4. Với từng MST, mở trang tra cứu trong tab riêng, nhận dạng CAPTCHA bằng OCR, gửi biểu mẫu và phân tích phản hồi (mục 7). CAPTCHA bị từ chối thì OCR lại theo số lần retry đã cấu hình; hết lượt thì bỏ qua MST và sang MST kế tiếp. Chương trình không có bước nhập CAPTCHA thủ công. Nếu có nhiều trang, chương trình lấy tiếp các trang đó.
5. Chụp ảnh tham chiếu, ghi kết quả của MST vào `progress.json` và tạo/cập nhật workbook đầu ra. Việc ghi file được điều phối tuần tự để tránh worker ghi đè checkpoint của nhau.
6. Khi dừng bằng Ctrl+C, chương trình vẫn ghi workbook từ các checkpoint đã có. Chạy lại cùng lệnh để tiếp tục các MST chưa hoàn thành.

## 4. Cài đặt và chạy

Yêu cầu Python tương thích với các gói trong `requirements.txt` và kết nối mạng tới cổng tra cứu.

```powershell
pip install -r requirements.txt
playwright install chromium
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx
```

### 4.1. Cấu hình lúc chạy: số worker và số lần retry

Người dùng thiết lập hai thông số khi chạy:

| Thông số | Tham số | Ý nghĩa | Hợp lệ | Mặc định |
|---|---|---|---|---|
| Số worker | `--workers N` | Số MST tra cứu đồng thời; mỗi worker dùng một phiên Chromium riêng. | `N >= 1` | `1` |
| Số lần retry OCR | `--retries N` | Số lần OCR lại khi web từ chối CAPTCHA. Tổng số lần OCR cho mỗi MST = `N + 1`. | `N >= 0` | `1` |

Nếu không truyền tham số và chạy trong terminal, chương trình hỏi ngay khi khởi động (Enter để dùng mặc định):

```
Số worker chạy đồng thời [mặc định 1]: 2
Số lần retry OCR khi captcha sai [mặc định 1]: 3
```

Nếu không có terminal (chạy bằng lịch, pipe...) và không truyền tham số, chương trình dùng giá trị mặc định. Tham số dòng lệnh luôn được ưu tiên so với câu hỏi.

```powershell
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --workers 2 --retries 3
```

Hãy bắt đầu với số worker nhỏ; số worker cao làm tăng tải mạng, CPU và số cửa sổ trình duyệt. Không chạy nhiều tiến trình độc lập cùng dùng một file `progress.json` hoặc workbook đầu ra.

Tuỳ chọn thường dùng:

```powershell
# Chạy thử một số MST đầu danh sách
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --limit 2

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

Cấu hình mặc định xử lý MST tuần tự trong một tiến trình Python. Người dùng có thể đặt xử lý đồng thời bằng `--workers N` hoặc nhập lúc khởi động; mỗi worker là một luồng trong tiến trình Python và tự tạo/điều khiển một phiên Playwright cùng Chromium riêng trong chính luồng đó. Cách cô lập này là bắt buộc với Playwright Sync API. Kết quả checkpoint và Excel được ghi lần lượt sau khi từng MST hoàn tất.

Các bước tiết kiệm thời gian an toàn trong cấu hình hiện tại:

- Dùng checkpoint để tiếp tục sau gián đoạn thay vì tra lại MST đã xong.
- Dùng `--limit` để kiểm tra quy trình trên một nhóm nhỏ trước khi chạy toàn bộ.
- Giữ nguyên một lượt chạy ổn định; CAPTCHA và thời gian phản hồi của website thường chiếm phần đáng kể của tổng thời gian.
- Nếu OCR không nạp được, chương trình dừng; cài các phụ thuộc từ `requirements.txt` và kiểm tra thư mục `model/`.
- Tăng `--retries` làm giảm số MST bị bỏ qua vì OCR sai, nhưng mỗi lần retry thêm một lượt tải CAPTCHA và gửi biểu mẫu.
- Tăng `--workers` từ từ; CAPTCHA, thời gian phản hồi website và tài nguyên máy có thể giới hạn mức tăng tốc.
- Không chạy nhiều bản sao tiến trình cùng lúc với chung `progress.json`/Excel; mỗi bản sao có thể tra trùng và ghi đè trạng thái của bản còn lại.

## 7. Điều kiện luồng chạy OCR CAPTCHA

Luồng chạy hoàn toàn tự động, không có bước nhập CAPTCHA thủ công hay câu hỏi giữa chừng. Gọi `R` là số lần retry người dùng đã cấu hình (mục 4.1); mỗi MST được OCR tối đa `R + 1` lần, mỗi lần dùng CAPTCHA mới.

### 7.1. Phân loại phản hồi của website

Sau mỗi lần gửi biểu mẫu, chương trình phân loại phản hồi (so khớp không phân biệt dấu/hoa thường trong khối kết quả `.ckCtn`):

| Phản hồi của website | Ý nghĩa | Hành động |
|---|---|---|
| Có bảng kết quả | CAPTCHA đúng, có quyết định cưỡng chế | Lấy kết quả (kể cả nhiều trang), ghi checkpoint. |
| "Không tìm thấy kết quả phù hợp" | CAPTCHA đúng, MST không có kết quả | **Bỏ qua MST**, không checkpoint, sang MST kế tiếp. Không tính là lỗi OCR và không retry. |
| "Mã xác nhận không hợp lệ!" | CAPTCHA sai | Vào luồng retry OCR (mục 7.2). |
| Không thuộc ba loại trên (lỗi mạng, web đổi giao diện...) | Không xác định | Tính như một lần thất bại và vào luồng retry OCR (mục 7.2). |

Chuỗi so khớp nằm ở hằng số `MSG_INVALID_CAPTCHA` và `MSG_NO_RESULT` trong `gdt_cuongche.py`; sửa tại đó nếu website đổi câu chữ.

### 7.2. Luồng retry OCR

| Tình huống | Hành động |
|---|---|
| OCR lần `k` bị từ chối (hoặc model không đọc được ký tự, hoặc lỗi OCR) và `k < R + 1` | Tải CAPTCHA mới, OCR lần `k + 1`. |
| OCR lần `R + 1` vẫn thất bại | **Bỏ qua MST này**, không checkpoint, sang MST kế tiếp. |
| Bất kỳ lần nào có bảng kết quả hoặc "Không tìm thấy kết quả phù hợp" | Dừng retry và xử lý theo mục 7.1. |

```
Gửi biểu mẫu -> phân loại phản hồi
  |- có bảng kết quả ------------------> lấy kết quả, ghi checkpoint
  |- "Không tìm thấy kết quả phù hợp" -> bỏ qua MST, sang MST kế tiếp
  `- "Mã xác nhận không hợp lệ!" / không xác định
        |- đã OCR < R + 1 lần -> CAPTCHA mới, OCR lại
        `- đã OCR R + 1 lần   -> bỏ qua MST, sang MST kế tiếp
```

Ví dụ với `--retries 1`: OCR lần 1 sai, OCR lần 2 sai thì MST bị bỏ qua. Với `--retries 0`: OCR một lần, sai là bỏ qua ngay.

### 7.3. Trang kết quả thứ 2 trở đi

Khi MST có nhiều trang, chương trình dùng lại CAPTCHA đã được web chấp nhận ở trang 1. Nếu web từ chối, chương trình OCR lại theo cùng quy tắc retry. Nếu vẫn không lấy được trang đó, chương trình ghi cảnh báo và lưu các trang đã lấy được.

### 7.4. Lưu ý khi chạy nhiều worker

Các worker chạy độc lập: số lần retry áp dụng riêng cho từng MST, không có trạng thái chung giữa các worker. Checkpoint và Excel được ghi tuần tự sau khi từng MST hoàn tất.

### 7.5. MST bị bỏ qua

MST bị bỏ qua (do hết lượt retry, do "Không tìm thấy kết quả phù hợp" hoặc do lỗi mạng/timeout) không có checkpoint: dòng của MST đó trong Excel chỉ có STT và MST, và MST sẽ được tra lại ở lần chạy sau. Chương trình không phân biệt MST "không có kết quả" với MST "thất bại OCR" trong Excel; xem log trên terminal để biết lý do.

## 8. Khắc phục sự cố

| Triệu chứng | Cách xử lý |
|---|---|
| Không tìm thấy sheet | Kiểm tra chính tả tên sheet hoặc truyền `--sheet`. |
| Không tìm thấy cột MST | Đảm bảo hàng 1 có tiêu đề `Mã số thuế`. |
| Không mở được Chromium | Chạy `playwright install chromium` trong đúng môi trường Python. |
| OCR không nạp được (chương trình dừng) | Kiểm tra các gói trong `requirements.txt` và hai file trong `model/`. |
| Nhiều MST bị bỏ qua do CAPTCHA bị từ chối | Tăng `--retries`, hoặc chạy lại cùng lệnh để tra các MST chưa có checkpoint. |
| Tham số `--manual-captcha` báo lỗi | Tham số này đã bị loại bỏ cùng luồng nhập tay; xóa tham số khỏi lệnh. |
| Chạy lại nhưng một số MST chưa có kết quả | Các MST lỗi hoặc bị bỏ qua (kể cả do hết lượt retry OCR) không có checkpoint; chạy lại cùng lệnh. |
| Excel không cập nhật được | Đóng workbook đang mở trong Excel rồi chạy lại; kiểm tra quyền ghi thư mục. |

## 9. Giới hạn và vận hành

- Công cụ phụ thuộc giao diện và cấu trúc HTML hiện thời của trang GDT; thay đổi phía website có thể làm bộ chọn hoặc phân tích kết quả cần cập nhật.
- Độ chính xác phụ thuộc vào model OCR; MST bị bỏ qua vì OCR sai cần chạy lại ở lần sau. Chương trình không có cơ chế nhập CAPTCHA thủ công.
- Nên giữ workbook đầu vào gốc và sao lưu `progress.json`, workbook kết quả cùng ảnh tham chiếu nếu cần lưu hồ sơ.
- Tránh chạy đồng thời nhiều phiên trên cùng các file đầu ra.
 