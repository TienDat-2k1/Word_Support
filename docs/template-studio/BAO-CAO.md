# Nghiệm thu Template Studio

## Sửa tìm kiếm và cập nhật danh sách

- Một dòng lỗi trước đây dừng toàn bộ lần phân tích, khiến bộ lọc tìm trên kết quả cũ. Studio nay cập nhật mọi dòng hợp lệ và đưa con trỏ đến dòng lỗi khi người dùng chọn thông báo. Ánh xạ được nhận diện theo trường và nguồn, nên đổi thứ tự dòng hoặc đọc lại tài liệu chưa thay đổi giữ được các vùng đã xác nhận.
- Kiểm thử UI dùng danh sách có dòng lỗi, tìm không dấu theo tên trường, tìm văn bản có ký tự ngoài BMP, cập nhật formatter đã xác nhận và hoàn tác. Kiểm thử riêng dùng vùng chọn trong bản chuẩn hóa nằm sau một placeholder đã chèn trong cùng đoạn và cửa sổ 880 × 500.
- Kiểm thử nhận diện dùng tài liệu tổng hợp có vai trò điều tra viên, địa chỉ, CCCD, năm sinh và mẫu ngày hệ thống. Đề xuất vùng đã có nội dung cần xác nhận. DOCX gốc tiếp tục được đối chiếu khi lưu mẫu.

## Kiến trúc

| Thành phần | Tích hợp |
| --- | --- |
| Bộ phân tích placeholder, formatter và bộ giải giá trị | Tái sử dụng `placeholder_service.py` và `formatter_registry.py` để kiểm tra biểu thức, tham số, chuỗi formatter và nguồn. |
| Scanner, Validator và cache mẫu | Tái sử dụng bộ duyệt đoạn và vùng Word của `word_service.py`, `template_validation_service.py` để kiểm tra mẫu và `template_service.py` để quản lý đường dẫn, cây mẫu và báo cáo. |
| Trường bắt buộc và Validation | Dùng `RequiredFieldsDialog`, quy tắc Validation và `Store.save_template_validation` sẵn có. |
| Multi-Record và xuất Word | Xuất bằng `export_service.py` với `RecordSource` và bộ giải giá trị hiện có. |
| Tác vụ nền | Dùng executor và hộp tiến độ chung cho đọc DOCX, đối chiếu, kiểm tra và lưu. Dữ liệu nhận diện nằm trong bản chụp của phiên Studio. Bản xem trước cập nhật đoạn bị ảnh hưởng khi xác nhận hoặc hoàn tác. |

Các tệp tính năng gồm `src/services/template_studio_document.py` để định vị vùng có thể chỉnh sửa và ghi gói DOCX, `src/services/template_studio_service.py` để phân tích, đối chiếu và xác thực, `src/ui_pyside/template_studio.py` để cấu hình, xem trước và lưu. `src/ui_pyside/templates.py` bổ sung lựa chọn trong luồng thêm mẫu. `tests/test_template_studio.py` kiểm thử dịch vụ và Qt. `scripts/smoke_pyside.py` chọn mục thêm trực tiếp trong kiểm thử quy trình hiện có.

Mốc đối chiếu là Git `6c9c316a92c78365bd185504538fad89bc03b4ed`. Bản chụp mã nền và bản sao những tệp có thay đổi từ trước được lưu cục bộ tại `Backups/TemplateStudio-checkpoint`.

## Kiểm thử

- Bộ hồi quy trước thay đổi qua **102 ca**. Bộ sau thay đổi qua **109 ca**, gồm 7 ca mới với dữ liệu tổng hợp. Bộ kiểm thử giao diện Qt hiện có chạy thành công ở DPI 100%, 125%, 150% và 200%.
- Kiểm thử nhận diện bao gồm đa run, Unicode, bí danh, nhãn gần đúng, nhiều nhãn cùng dòng, ngày chia phần, khoảng trống, tab leader, ô gộp, đầu/chân trang, bookmark, hyperlink, field code và nguồn record.
- Kiểm thử Qt thao tác chọn tay một đoạn có ký tự ngoài BMP, hoàn tác, xem trước, cấu hình trường bắt buộc và lưu. Kết nối socket Python bị chặn trong phép thử này.
- Kiểm tra lưu khi trùng tên, nguồn thay đổi, yêu cầu hủy và vùng chồng lấn. Studio ghi tệp tạm trước khi công bố mẫu mới. Trên Windows, thử khóa DOCX độc quyền bằng `CreateFileW` xác nhận thao tác báo lỗi truy cập và có thể phân tích lại sau khi nhả khóa. Mã băm của kho hồ sơ đang dùng trùng bản sao lúc bắt đầu.
- So sánh mẫu nghiệm thu trước và sau chuẩn hóa cho thấy 18 trong 19 thành phần gói Word giống từng byte. Phần thay đổi là `word/document.xml`. Kiểm thử cũng mở lại DOCX, kiểm tra CRC của ZIP, kiểu run, màu chữ, tab stop, bảng gộp, section và placeholder cũ. Một ca riêng thay đầu/chân trang và xác nhận phần ảnh, relationship và nội dung chính giống từng byte.
- Luồng xuất Word hiện có đọc mẫu thành công, áp dụng `upper` và `longday`, và điền đúng hai hồ sơ tổng hợp. Kiểm tra bằng Microsoft Word qua COM bị chặn vì phiên chạy không có phiên đăng nhập Office được COM sử dụng. Việc mở trong Word và đối chiếu dàn trang trực quan còn cần nghiệm thu trên desktop.

## Bản Portable

Gói QA Windows x64 có dung lượng 33,1 MiB, được lắp ráp từ wheel và mã nguồn thư viện có sẵn trong kho cục bộ. Trình kiểm tra đã giải nén ZIP, xác nhận SHA-256, chạy EXE từ thư mục làm việc khác, khởi chạy bằng shortcut và kiểm tra các quy trình dữ liệu, Word, Excel và Multi-Record trong bản đóng gói. Thời gian mở cửa sổ trung vị qua ba lượt là 0,508 giây. Kho mẫu và hồ sơ trong ZIP khởi tạo trống.

Chạy lại bộ kiểm thử bằng PowerShell.

```powershell
$env:QT_QPA_PLATFORM = 'offscreen'
.\.venv\Scripts\python.exe -m unittest discover -s tests -q
.\.venv\Scripts\python.exe -m scripts.smoke_pyside
```

## Hiệu năng

Đo trên Windows 11 x64, CPython 3.15.2, 12 CPU logic, với `scripts.benchmark_performance.py`. Dữ liệu tổng hợp gồm 10.000 hồ sơ và 38 mẫu. Thời gian tính theo mili giây. RAM là peak working set của tiến trình benchmark.

| Phép đo | Trước, median | Sau, median | Trước, p95 | Sau, p95 |
| --- | ---: | ---: | ---: | ---: |
| Khởi động | 436,0 | 419,5 | 472,8 | 469,7 |
| Quét 38 mẫu, cache trống | 985,4 | 1.000,9 | 1.100,1 | 1.113,7 |
| Quét 38 mẫu, có cache | 33,4 | 33,5 | 49,0 | 55,8 |
| Đọc trường một mẫu | 19,5 | 26,9 | 33,4 | 42,5 |
| Kiểm tra trước khi xuất 38 mẫu | 41,9 | 41,1 | 52,9 | 64,2 |
| Xuất 38 mẫu | 1.990,3 | 1.975,4 | 2.125,7 | 2.213,6 |
| RAM đỉnh, MiB | 360,5 | 367,2 | — | — |

Studio được nạp khi chọn chế độ chuẩn hóa. Trên DOCX tổng hợp 2.000 đoạn, đọc và đối chiếu trong 15 lần chạy đạt **156,6 ms median** và **380,1 ms p95**. Kiểm tra Qt offscreen ghi nhận 9 nhịp của bộ định thời GUI 16 ms trong 190,3 ms chạy tác vụ đọc tài liệu. Các số đo phụ thuộc tải máy. Việc dựng bố cục trong Microsoft Word nằm ngoài phép đo.
