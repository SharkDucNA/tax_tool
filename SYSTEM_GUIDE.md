Tài liệu hệ thống tra cứu quyết định cưỡng chế thuế
1. Mục đích

Công cụ đọc danh sách mã số thuế (MST) từ workbook Excel, tra cứu quyết định cưỡng chế nợ thuế trên cổng Tổng cục Thuế, lưu ảnh tham chiếu và xuất kết quả thành workbook Excel. Công cụ chạy cục bộ trên máy người dùng bằng Python và Chromium do Playwright điều khiển.

2. Thành phần
Thành phần	Vai trò
gdt_cuongche.py	Điều phối nhập Excel, tra cứu web, phân tích HTML, ghi checkpoint và xuất báo cáo.
sample_import.xlsx	Workbook mẫu; sheet CUONG CHE THUE có cột Mã số thuế ở hàng tiêu đề.
model/captcha.onnx	Model OCR CAPTCHA chạy trên CPU.
model/model_config.json	Kích thước ảnh và bộ ký tự model nhận dạng.
progress.json	Kết quả checkpoint theo MST để lần chạy sau bỏ qua MST đã hoàn tất.
screenshots/	Ảnh CAPTCHA tạm và ảnh chụp trang kết quả.
ket_qua_cuong_che.xlsx	Báo cáo đầu ra; có 15 cột kết quả.
3. Luồng xử lý
Đọc cột Mã số thuế trong sheet được chọn; bỏ giá trị rỗng và MST trùng.
Đọc progress.json và chỉ xếp các MST chưa có checkpoint vào danh sách tra cứu.
Nạp model OCR nếu không bật --manual-captcha, mở một phiên Chromium có giao diện. Số worker xử lý đồng thời cấu hình bằng --workers; mỗi worker dùng phiên trình duyệt riêng.
Với từng MST, mở trang tra cứu trong tab riêng, nhận dạng CAPTCHA bằng OCR (tối đa 2 lần, xem mục 7), gửi biểu mẫu và phân tích bảng kết quả. Nếu OCR thất bại, chương trình bỏ qua MST hoặc hỏi người dùng theo điều kiện ở mục 7. Nếu có nhiều trang, chương trình lấy tiếp các trang đó.
Chụp ảnh tham chiếu, ghi kết quả của MST vào progress.json và tạo/cập nhật workbook đầu ra. Việc ghi file được điều phối tuần tự để tránh worker ghi đè checkpoint của nhau.
Khi dừng bằng Ctrl+C, chương trình vẫn ghi workbook từ các checkpoint đã có. Chạy lại cùng lệnh để tiếp tục các MST chưa hoàn thành.
4. Cài đặt và chạy

Yêu cầu Python tương thích với các gói trong requirements.txt và kết nối mạng tới cổng tra cứu.

powershell
pip install -r requirements.txt
playwright install chromium
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx

Đặt số MST chạy đồng thời bằng --workers (mặc định 1):

powershell
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --workers 2

Mỗi worker sử dụng một phiên Chromium riêng. Prompt nhập CAPTCHA thủ công được khóa và hỏi lần lượt để tránh nhập nhầm MST. Hãy bắt đầu với số nhỏ; số worker cao làm tăng tải mạng, CPU và số cửa sổ/tab trình duyệt. Không chạy nhiều tiến trình độc lập cùng dùng một file progress.json hoặc workbook đầu ra.

Tuỳ chọn thường dùng:

powershell
# Chạy thử một số MST đầu danh sách
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --limit 2

# Luôn nhập CAPTCHA thủ công
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --manual-captcha

# Chọn sheet, thư mục ảnh hoặc file checkpoint khác
python gdt_cuongche.py --input danh_sach.xlsx --sheet "CUONG CHE THUE" --output ket_qua.xlsx --shots screenshots --progress progress.json

Các đường dẫn mặc định là tương đối với thư mục hiện hành khi chạy lệnh. Hãy chạy từ thư mục dự án hoặc truyền đường dẫn rõ ràng.

5. Dữ liệu đầu vào và đầu ra
Sheet đầu vào mặc định: CUONG CHE THUE.
Dòng 1 phải có tiêu đề chứa Mã số thuế (không phân biệt chữ hoa/thường); dữ liệu bắt đầu từ dòng 2.
MST được chuyển thành chuỗi, giá trị trùng lặp bị loại.
Workbook đầu ra ghi 15 trường, từ STT, Mã số thuế, thông tin quyết định, trạng thái, ảnh tham chiếu đến thời điểm cập nhật.
Ảnh tham chiếu trong Excel trỏ tới file ảnh được lưu trong screenshots/.
progress.json là checkpoint làm việc, không phải bản báo cáo thay thế cho Excel. Nếu cần tra cứu lại toàn bộ, hãy lưu bản sao kết quả/checkpoint trước rồi chủ động di chuyển hoặc đổi tên checkpoint cũ.
6. Hiệu suất và mô hình worker

Cấu hình mặc định xử lý MST tuần tự trong một tiến trình Python. Có thể bật xử lý đồng thời bằng --workers N; mỗi worker là một luồng trong tiến trình Python và tự tạo/điều khiển một phiên Playwright cùng Chromium riêng trong chính luồng đó. Cách cô lập này là bắt buộc với Playwright Sync API. Kết quả checkpoint và Excel được ghi lần lượt sau khi từng MST hoàn tất.

Các bước tiết kiệm thời gian an toàn trong cấu hình hiện tại:

Dùng checkpoint để tiếp tục sau gián đoạn thay vì tra lại MST đã xong.
Dùng --limit để kiểm tra quy trình trên một nhóm nhỏ trước khi chạy toàn bộ.
Giữ nguyên một lượt chạy ổn định; CAPTCHA và thời gian phản hồi của website thường chiếm phần đáng kể của tổng thời gian.
Nếu OCR không nạp được, cài các phụ thuộc từ requirements.txt; việc nhập CAPTCHA thủ công làm tăng thời gian thao tác.
Tăng --workers từ từ; CAPTCHA, thời gian phản hồi website và tài nguyên máy có thể giới hạn mức tăng tốc.
Không chạy nhiều bản sao tiến trình cùng lúc với chung progress.json/Excel; mỗi bản sao có thể tra trùng và ghi đè trạng thái của bản còn lại.
7. Điều kiện luồng chạy OCR CAPTCHA
7.1. Phân loại phản hồi của website

Sau mỗi lần gửi biểu mẫu, chương trình phân loại phản hồi (so khớp không phân biệt dấu/hoa thường trong khối kết quả .ckCtn):

Phản hồi của website	Ý nghĩa	Hành động
Có bảng kết quả	CAPTCHA đúng, có quyết định cưỡng chế	Lấy kết quả (kể cả nhiều trang), ghi checkpoint. Nếu CAPTCHA do OCR, bộ đếm thất bại OCR về 0.
"Không tìm thấy kết quả phù hợp"	CAPTCHA đúng, MST không có kết quả	Bỏ qua MST, không checkpoint, sang MST kế tiếp. Không tính là lỗi OCR; nếu CAPTCHA do OCR, bộ đếm thất bại OCR về 0.
"Mã xác nhận không hợp lệ!"	CAPTCHA sai	Mới vào luồng điều kiện OCR thất bại (mục 7.2).
Không thuộc ba loại trên (lỗi mạng, web đổi giao diện...)	Không xác định	Không tính là OCR thất bại; hỏi người dùng r / n / s như mục 7.3.

Chuỗi so khớp nằm ở hằng số MSG_INVALID_CAPTCHA và MSG_NO_RESULT trong gdt_cuongche.py; sửa tại đó nếu website đổi câu chữ.

7.2. Luồng OCR khi web báo "Mã xác nhận không hợp lệ!"

Mỗi MST được OCR tối đa 2 lần, mỗi lần dùng CAPTCHA mới. Một lần OCR bị coi là thất bại khi web báo mã không hợp lệ, hoặc model không đọc được ký tự nào / gặp lỗi.

Tình huống	Hành động
OCR lần 1 bị web từ chối	Tải CAPTCHA mới, OCR lần 2.
OCR lần 2 bị từ chối, chưa có MST nào thất bại OCR liền trước (bộ đếm = 1)	Bỏ qua MST này, không checkpoint, sang MST kế tiếp.
OCR lần 2 bị từ chối, MST liền trước cũng đã thất bại OCR (bộ đếm >= 2)	Hỏi người dùng: m nhập CAPTCHA thủ công cho MST này, hoặc q kết thúc chương trình.
Người dùng chọn m	MST này nhập tay. Nếu web lại báo mã không hợp lệ, chương trình hỏi lại CAPTCHA ngay (không OCR lại); Enter trống = bỏ qua MST.
Người dùng chọn q	Dừng, không mở thêm phiên mới, ghi workbook từ các checkpoint đã có.

Bộ đếm chỉ về 0 khi web chấp nhận một CAPTCHA do OCR (có bảng kết quả hoặc "Không tìm thấy kết quả phù hợp"). Nhập tay không đặt lại bộ đếm, nên nếu OCR hỏng liên tục, chương trình hỏi ở mọi MST thất bại tiếp theo thay vì bỏ qua tiếp.

Gửi form -> phân loại phản hồi
  |- có bảng kết quả ----------------> lấy kết quả, reset bộ đếm
  |- "Không tìm thấy kết quả phù hợp"-> bỏ qua MST, sang MST kế tiếp (reset bộ đếm)
  |- "Mã xác nhận không hợp lệ!" -----> OCR lần 1 sai -> OCR lần 2
  |                                        | sai
  |                                        v
  |                              bộ đếm thất bại OCR liên tiếp += 1
  |                                 = 1 |        | >= 2
  |                                     v        v
  |                           bỏ qua MST,     hỏi người dùng:
  |                           sang MST kế     m = nhập tay MST này
  |                                           q = kết thúc chương trình
  `- không xác định -----------------> hỏi r / n / s

Ví dụ: MST A bị web báo mã không hợp lệ 2 lần thì bị bỏ qua. MST B (kế tiếp) cũng bị báo 2 lần thì chương trình hỏi m/q. Nếu B được web chấp nhận ngay (kể cả khi kết quả là "Không tìm thấy kết quả phù hợp") thì bộ đếm về 0 và A vẫn chờ lần chạy sau.

7.3. Nhập tay, phản hồi không xác định và lỗi mạng
Khi nhập tay, Enter trống tại dấu nhắc CAPTCHA sẽ bỏ qua MST đó; MST bị bỏ qua không được checkpoint và được xử lý ở lần chạy tiếp theo.
Khi phản hồi không thuộc ba loại ở mục 7.1, chương trình cho phép chọn r để nhập CAPTCHA lại, n để đánh dấu không có quyết định hoặc s để bỏ qua. Chỉ chọn n khi đã xác nhận nội dung web thể hiện không có dữ liệu; nếu lỗi CAPTCHA/mạng, hãy thử lại hoặc bỏ qua.
Một số lỗi mạng/timeout được in ra và MST tương ứng không checkpoint; lần chạy sau sẽ thử lại.
--manual-captcha hoặc OCR không nạp được: bỏ qua toàn bộ luồng OCR ở trên, mọi MST nhập tay.
7.4. Lưu ý khi chạy nhiều worker

Bộ đếm thất bại OCR liên tiếp dùng chung cho mọi worker và tính theo thứ tự các MST thất bại phát sinh, không theo thứ tự trong Excel. Prompt m/q được khóa để chỉ hỏi lần lượt từng MST. Khi chọn q, các worker đang chạy dừng ở điểm kiểm tra kế tiếp và các MST chưa bắt đầu không được mở phiên mới.

7.5. Lưu ý về MST không có kết quả

MST bị web báo "Không tìm thấy kết quả phù hợp" bị bỏ qua nên không có checkpoint: dòng của MST đó trong Excel chỉ có STT và MST, và MST sẽ được tra lại ở mỗi lần chạy sau.

8. Khắc phục sự cố
Triệu chứng	Cách xử lý
Không tìm thấy sheet	Kiểm tra chính tả tên sheet hoặc truyền --sheet.
Không tìm thấy cột MST	Đảm bảo hàng 1 có tiêu đề Mã số thuế.
Không mở được Chromium	Chạy playwright install chromium trong đúng môi trường Python.
OCR không nạp được	Kiểm tra các gói trong requirements.txt và hai file trong model/; có thể dùng --manual-captcha.
Chương trình hỏi m/q	OCR thất bại 2 lần ở hai MST liên tiếp (mục 7.2). Chọn m để nhập tay hoặc q để dừng rồi kiểm tra OCR/website.
CAPTCHA bị từ chối	Tải/nhập mã mới theo hướng dẫn hiện trên terminal.
Chạy lại nhưng một số MST chưa có kết quả	Các MST lỗi hoặc bị bỏ qua (kể cả bị bỏ qua do OCR thất bại 2 lần) không có checkpoint; chạy lại cùng lệnh.
Excel không cập nhật được	Đóng workbook đang mở trong Excel rồi chạy lại; kiểm tra quyền ghi thư mục.
9. Giới hạn và vận hành
Công cụ phụ thuộc giao diện và cấu trúc HTML hiện thời của trang GDT; thay đổi phía website có thể làm bộ chọn hoặc phân tích kết quả cần cập nhật.
CAPTCHA có thể cần người dùng can thiệp (khi OCR thất bại liên tiếp ở hai MST); đây không phải dịch vụ chạy nền hoàn toàn tự động.
Nên giữ workbook đầu vào gốc và sao lưu progress.json, workbook kết quả cùng ảnh tham chiếu nếu cần lưu hồ sơ.
Tránh chạy đồng thời nhiều phiên trên cùng các file đầu ra.