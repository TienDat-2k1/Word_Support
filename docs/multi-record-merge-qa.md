# Báo cáo QA Multi-Record Merge

## Phạm vi và baseline

Baseline lấy từ commit `b50cc02` cùng bản sửa Template Studio đã có trong cây làm việc khi bắt đầu. Bộ `unittest` ban đầu đạt **139/139**. Các ca kiểm thử dùng biểu mẫu và hồ sơ giả lập trong thư mục riêng. Tệp nguồn dùng trong các ca tích hợp được đối chiếu từng byte sau ánh xạ hoặc xuất.

Template Studio dùng chung tọa độ đoạn, run và ô Word cho thông tin chung và mọi record. Tên đầy đủ `recordN.Tên trường` chỉ tham gia chọn dữ liệu, tạo placeholder và kiểm tra. Khi xuất, từng mẫu nhận snapshot hồ sơ theo ID. Bộ kiểm tra và formatter dùng cùng một resolver với bước điền Word.

## Phát hiện và khắc phục

| Phát hiện | Nguyên nhân và bản sửa | Trước → sau |
|---|---|---|
| Chọn tất cả kết quả có thể gom cùng một chuỗi từ hai nhóm người | Bước lập danh sách chỉ lọc xung đột vật lý và phạm vi đặt tay. Khi chọn tất cả cho một record, Studio giờ loại kết quả thuộc nhóm khác đã nhận diện và hiển thị lý do. Vị trí được chọn riêng vẫn đi qua xác nhận nếu thuộc nhóm khác. | FAIL → PASS |
| Đổi nguồn khi xác nhận có thể đánh dấu nhầm dòng trường | Trạng thái ánh xạ đi theo dòng được chọn ban đầu. Nếu trường đích đã có trong danh sách, trạng thái, formatter và lịch sử chỉnh sửa giờ đi theo định danh đầy đủ của trường đích. | FAIL → PASS |
| Xuất thử trong Create Mode có thể dừng vì lỗi | Bước bảo vệ tệp nguồn đọc thuộc tính của biểu mẫu thư viện khi Create Mode chỉ có tài liệu vừa nhập. Bản sửa kiểm tra các đường dẫn nguồn hiện có. | FAIL → PASS |
| Ghi chú XML có thể làm Studio không phân tích được DOCX | Parser đọc thẻ của nút ghi chú như tên phần tử Word. Studio và bộ điền Word giờ bỏ qua nút ghi chú khi tính tọa độ, đồng thời giữ nguyên nút trong DOCX. | FAIL → PASS |
| Hộp chọn nguồn báo thiếu trường đã có giá trị mặc định | Giao diện đếm trực tiếp giá trị trống. Bản sửa dùng kết quả của Validator, gồm quy tắc mặc định và trường bắt buộc. | FAIL → PASS |

### Tệp thay đổi trong lượt QA

- Lọc phạm vi khi chọn tất cả, chuyển định danh chủ sở hữu, giữ đồng bộ Undo/Redo và bảo vệ đường dẫn xuất thử. [template_studio.py](../src/ui_pyside/template_studio.py)
- Bảo toàn nút XML khi định vị chỗ ánh xạ và khi gom text run để điền Word. [template_studio_document.py](../src/services/template_studio_document.py), [word_service.py](../src/services/word_service.py)
- Hiển thị số trường thiếu theo quy tắc kiểm tra của từng nguồn. [multi_record.py](../src/ui_pyside/multi_record.py)
- Thêm năm ca tự động về tách nguồn, chuyển chủ sở hữu và lịch sử, xuất thử, cấu trúc XML và chi phí đánh giá biểu thức. [test_multi_record.py](../tests/test_multi_record.py), [test_template_studio.py](../tests/test_template_studio.py)

## Kết quả kiểm thử

| Hạng mục | Trạng thái | Bằng chứng |
|---|---|---|
| Bản sửa dấu ngắt Word | PASS | Vùng chữ ở các dòng trong cùng đoạn được ánh xạ trên DOCX và DOC nhị phân do Microsoft Word tạo và chuyển đổi. Dấu ngắt, run và kiểu chữ được giữ ở các vị trí đã đối chiếu. Vùng thực sự không hỗ trợ vẫn bị chặn. |
| Tính độc lập của các record | PASS | 12 nguồn với 1.800 lần xuất hiện trường, gồm các giá trị trùng nhau. Khi record2 thiếu địa chỉ, hệ thống yêu cầu xác nhận vùng trống dù thông tin chung có địa chỉ. Cập nhật riêng record2 rồi xuất lại chỉ thay đổi khối thuộc record2. |
| Placeholder, formatter và validation | PASS | Kiểm tra trường chung, namespace chuẩn hóa, toàn bộ formatter trong registry, `age` tham chiếu chéo, ngày lỗi, quy tắc CCCD, trường bắt buộc, giá trị mặc định, nguồn thiếu và quy tắc cho phép dùng trùng hồ sơ. |
| Chọn và cập nhật hồ sơ | PASS | Chọn bằng ID khi tên hiển thị trùng, gán và hoán đổi record1/record2, dùng bản nháp hiện tại, cập nhật hoặc xóa hồ sơ sau khi mở hộp thoại và tải lại nguồn. |
| Search và đa vùng chọn | PASS | Gán 10/10 cho một record và 5/10 khi hai nhóm có cùng nội dung. Đổi nguồn sau khi chọn, xác nhận, hoàn tác, làm lại và nhận diện lại giữ đúng vị trí. |
| Create Mode và Edit Mode | PASS | Kiểm tra mẫu thường và mẫu đa record, ánh xạ tay, gán hàng loạt, xuất thử trước khi lưu, mở lại, chỉnh sửa và xuất Word. |
| Giao dịch lưu, cấu hình và phiên làm việc | PASS | Các ca lỗi giữa giao dịch, khôi phục khi mở lại, lưu bản mới, hủy sửa, cập nhật nguồn và mở tài liệu khác trong cùng phiên đều chạy qua. |
| DOCX và tính toàn vẹn cấu trúc | PASS | So sánh nội dung đầu ra, run, bảng và ô gộp, ảnh, header/footer, section, dấu ngắt và các thành phần XML ngoài vùng thay thế trong các fixture. |
| Hồi quy Word Support | PASS | 144/144 kiểm thử, cùng smoke PySide6 offscreen ở tỷ lệ 150%. Bao phủ quản lý hồ sơ và biểu mẫu, mẫu ngoài kho, nhập và xuất, sao lưu và khôi phục. |
| Chẩn đoán EXE Windows | PASS | Bản Portable 1.6.1 có sẵn và bản EXE QA dựng từ mã hiện tại đều trả mã thoát 0 với các phép thử Multi-Record, Template Studio, lưu trữ, Validation, Word và Excel. Mỗi bản chạy trong thư mục dữ liệu giả lập riêng. |
| Đối chiếu phân trang bằng mắt trên Word desktop | NOT TESTED | Kiểm thử đã xác minh dữ liệu, run và cấu trúc DOCX. Cần đối chiếu trực quan số trang, lề, dòng và vị trí ảnh trên các mẫu đại diện khi nghiệm thu bố cục. |
| Hiệu năng trên hồ sơ lớn ngoài quy mô fixture | NOT TESTED | Benchmark dùng 12 nguồn và 1.440 vị trí. |

## Hiệu năng trước và sau

Trung vị của năm lần chạy trên cùng máy Windows, với 12 nguồn, 24 trường được ánh xạ và 1.440 vị trí trong DOCX. Các số đo CPU và RAM áp dụng cho tiến trình benchmark trong cả năm lần, gồm tạo dữ liệu thử. Thời gian mở và lưu bao gồm I/O cục bộ.

| Công đoạn | Trước | Sau |
|---|---:|---:|
| Mở và phân tích DOCX | 77,24 ms | 78,89 ms |
| Nhận diện trường | 33,07 ms | 33,97 ms |
| Tạo 12 snapshot nguồn trong bộ nhớ | 0,04 ms | 0,04 ms |
| Tìm 720 kết quả | 13,05 ms | 12,85 ms |
| Ánh xạ và kiểm tra 1.440 vị trí | 98,14 ms | 100,95 ms |
| Kết xuất xem trước | 11,53 ms | 13,02 ms |
| Lưu DOCX đã chuẩn bị | 9,34 ms | 4,35 ms |
| Điền và xuất Word | 102,96 ms | 100,99 ms |
| Tổng thời gian CPU | 2,97 s | 2,70 s |
| Tổng thời gian thực | 3,31 s | 3,06 s |
| RAM đỉnh của tiến trình | 319,7 MiB | 319,9 MiB |

Chênh lệch tuyệt đối ở từng công đoạn dưới 5 ms trong phép đo này. Kiểm thử tải lớn còn xác minh 62 biểu thức duy nhất chỉ được đánh giá 62 lần khi xuất 1.802 lần xuất hiện, kể cả hai thẻ thông tin chung.

## Giới hạn kỹ thuật

- Studio giữ các rào chắn cho trường Word tự động, hyperlink, hộp chữ, đối tượng nhúng, content control và vùng theo dõi thay đổi. Ánh xạ tay theo từng phần áp dụng cho vùng chữ bị ngăn bởi dấu ngắt, bookmark hoặc ranh giới ô.
- Phạm vi tự động của thao tác chọn tất cả dựa vào tiêu đề nhóm nhận diện được. Với tài liệu thiếu tiêu đề rõ ràng, kết quả cần được chọn theo vị trí.
- Gán hồ sơ cho các vai trò có hiệu lực trong lần xuất hiện tại. Bộ kiểm thử xác nhận ID hồ sơ, namespace, formatter và cấu hình kiểm tra được giữ qua các lần lưu và mở lại.

## Kết luận

Multi-Record Merge đạt QA trên các luồng đã kiểm thử. Các lỗi tái hiện trong lượt rà soát đã được khắc phục. Đối chiếu bố cục bằng mắt trên Word desktop nằm trong phần nghiệm thu trực quan.
