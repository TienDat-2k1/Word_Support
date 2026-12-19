# Nghiệm thu Word Support 1.4.0

## Mốc khôi phục và bảo toàn dữ liệu

Mốc mã nguồn trước khi nâng cấp là commit `a0eac6d8ff066082fbab4711a2ee22e9cfeacf35`. Bộ kiểm thử ban đầu đạt 79 bài. Các phép đo dùng dữ liệu và biểu mẫu tổng hợp. Kho hồ sơ và các tệp trong `Templates` được giữ nguyên trong quá trình triển khai.

Kho vẫn sử dụng JSON cục bộ. Có thể nâng cấp bằng cách giải nén bản Portable vào thư mục mới và sao chép dữ liệu theo hướng dẫn. Để quay lui, giữ một bản sao hồ sơ vừa sửa rồi mở lại bản Portable cũ cùng dữ liệu trước nâng cấp. Dùng lại bản sao các mẫu cũ nếu đã đưa cú pháp mới vào DOCX. [Sao lưu, nâng cấp và quay lui](RELEASE_GUIDE.md#sao-lưu-nâng-cấp-và-quay-lui)

## Kiến trúc trước và sau khi nâng cấp

| Khu vực | Trước khi nâng cấp | Thay đổi |
| --- | --- | --- |
| Hồ sơ | Ứng dụng nạp và xác thực toàn bộ JSON. Khi lưu, kho có khóa ghi và kiểm tra phiên bản tệp. | Xuất toàn bộ đọc kho đã lưu một lần trong luồng nền. Khi sửa hồ sơ, giữ các thuộc tính ngoài tên và trường dữ liệu đã có. |
| Excel | Đọc XLSX/CSV, tạo tệp mẫu và cập nhật bảng đích cho một hồ sơ đang mở. | Thêm xuất toàn bộ bằng chế độ ghi tuần tự, tổng hợp cột trên dữ liệu đã lưu. Tệp chỉ được thay khi ZIP hoàn thành. |
| Placeholder | Thẻ được tách bằng nhiều đường xử lý. Bộ điền và bộ kiểm tra có quy tắc riêng cho ba phần ngày. | Một bộ phân tích xác định nguồn, độ lệch và chuỗi formatter. Bộ kiểm tra, nhận diện trường, xem trước và điền DOCX sử dụng kết quả này. |
| Ngày tháng | Biến `today` được đọc theo từng tài liệu. Tách phần ngày cần ngày đầy đủ. | Dùng ngày cục bộ cố định cho cả lô, tính theo lịch và giữ độ chính xác của ngày sinh được khai báo. |
| Biểu mẫu Word | Có bộ nhớ đệm theo đường dẫn, thông tin phiên bản tệp và dữ liệu đã quét. Khi xuất, khâu kiểm tra và khâu điền cùng duyệt lại văn bản. | Giữ cache báo cáo theo phiên bản tệp và liên kết lại tên trường theo hồ sơ mà không quét thư mục. Khi điền, tái sử dụng vị trí thẻ tìm thấy trong lần kiểm tra tài liệu đang mở. |
| Giao diện | Đã có cây mẫu nhiều cấp và tác vụ nền có thể hủy. | Thêm tiến trình Excel, trợ giúp cú pháp và cảnh báo ngày dựa trên đúng biểu thức mà mẫu sử dụng. |

Cơ sở dữ liệu là một tệp JSON. Các thao tác đọc hàng loạt dùng một ảnh chụp của tệp. Việc tìm tên dùng mô hình danh sách và dữ liệu đã chuẩn hóa trên máy.

## Các tệp thay đổi

| Khu vực | Tệp |
| --- | --- |
| Ngày và placeholder | `src/services/date_expression.py`, `src/services/formatter_registry.py`, `src/services/placeholder_service.py`, `src/config.py` |
| DOCX và kiểm tra | `src/services/word_service.py`, `src/services/template_validation_service.py`, `src/services/export_service.py` |
| Kho hồ sơ và XLSX | `src/services/record_export_service.py`, `src/services/storage_service.py` |
| Giao diện | `src/ui_pyside/window.py`, `src/ui_pyside/templates.py`, `src/ui_pyside/xlsx_dialog.py` |
| Kiểm thử và đo lường | `tests/test_placeholder_service.py`, `tests/test_record_export.py`, `src/diagnostics.py`, `scripts/smoke_pyside.py`, `scripts/check_portable.py`, `scripts/benchmark_performance.py` |
| Bản phát hành và hướng dẫn | `VERSION`, `CHANGELOG.md`, `README.md`, `docs/RELEASE_GUIDE.md`, `docs/PLACEHOLDERS.md`, `docs/UPGRADE_1.4.0.md` |

## Cú pháp và tình trạng kho mẫu

47 DOCX và 2 DOC được phát hiện. Trong số DOCX, 18 tệp dùng bí danh bộ tách ngày cũ và vẫn dùng được. Có hai tệp cần đóng đủ dấu ngoặc, đã được xác nhận có lỗi trên cả hai phiên bản.

| Tệp trong `Templates` | Vị trí |
| --- | --- |
| `2. Bắt tạm giam/TG1A - Danh sách giao, nhận trại.docx` | Nội dung, Bảng 1, hàng 3, cột 6, đoạn 1 |
| `2. Bắt tạm giam/TG3- Phiếu khám sức khỏe.docx` | Nội dung, đoạn 12, hai thẻ |

Hai tệp `1. Thủ tục ban đầu/125. Bien ban giao, nhan nguoi PT tu thu, dau thu.doc` và `1. Thủ tục ban đầu/24. Bien ban tiep nhan nguoi pham toi ra tu thu, dau thu.doc` cần chuyển thành DOCX để dùng làm mẫu xuất. [Cú pháp và bảng chuyển đổi](PLACEHOLDERS.md)

## Kiểm chứng offline

App Portable đi kèm Python và thư viện. Hồ sơ, thao tác định dạng, xuất DOCX và nhập/xuất Excel/CSV chạy cục bộ. Khi mở tệp bằng chương trình khác hoặc chuyển mẫu DOC cũ, Word Support gọi trình đọc tài liệu, Word hoặc LibreOffice đã cài trên máy. Tệp liên kết ra ngoài được xử lý theo thiết lập của trình đọc tài liệu.

Chẩn đoán mã nguồn đạt sáu kiểm tra về danh mục, kho JSON, khóa ghi, xuất Word, cập nhật XLSX và xuất toàn bộ XLSX. Trong lượt này, bộ kiểm tra chặn DNS, kết nối và gửi qua socket Python, với số lần ứng dụng thử gọi là 0. Gói Portable được dựng bằng wheel và mã nguồn thư viện từ cache cục bộ. [Lệnh dựng offline](BUILD_GUIDE.md)

86 bài unittest qua. Các bài mới bao phủ ngày nhuận, cuối tháng, ngày tháng thiếu thành phần, chuỗi formatter tiếng Việt, tên trường chứa dấu cộng hoặc trừ, ngày cục bộ dùng chung cho lô, Excel bảo toàn dữ liệu và tình huống hủy hoặc tệp đích bị khóa. Bộ thử luồng giao diện ở 100%, 125% và 150% DPI qua.

ZIP Portable 1.4.0 qua kiểm tra cấu trúc và SHA-256. EXE giải nén từ ZIP chạy thành công trên Windows 11 build 26200. Bộ kiểm tra chạy với PATH chỉ chứa thành phần Windows, từ shortcut và từ đường dẫn có dấu sau khi di chuyển thư mục. Trung vị ba lần khởi động tới cửa sổ là 0,509 giây và working set trung vị là 94,2 MiB. Windows 10 chưa được kiểm thử trong lượt này.

## Hiệu năng với dữ liệu tổng hợp

Windows 11 x64, CPython 3.15.2, cùng máy và cùng kịch bản cho hai bản. Dùng 20 lượt cho mỗi phép đo đối chiếu và 5 lượt cho xuất toàn bộ Excel. Đơn vị là mili giây.

| Tác vụ | Trung vị trước → sau | P95 trước → sau |
| --- | ---: | ---: |
| Khởi động tiến trình mã nguồn đến khi hiện cửa sổ | 408,3 → 424,2 | 456,0 → 495,2 |
| Tìm trong 10.000 tên hồ sơ | 1,7 → 1,9 | 2,3 → 3,2 |
| Nạp và giải mã kho 10.000 hồ sơ | 62,0 → 63,3 | 65,1 → 67,9 |
| Ghi kho 10.000 hồ sơ | 67,2 → 68,4 | 74,3 → 84,7 |
| Duyệt và kiểm tra 38 mẫu từ đầu | 410,4 → 401,9 | 460,1 → 435,1 |
| Duyệt lại 38 mẫu với cache | 7,6 → 8,3 | 9,1 → 9,0 |
| Nhận diện trường trong một DOCX chưa cache | 8,2 → 8,5 | 15,0 → 10,7 |
| Kiểm tra trước khi xuất 38 mẫu với cache | 8,3 → 7,6 | 9,9 → 10,5 |
| Xuất 38 DOCX | 767,6 → 763,0 | 862,7 → 820,3 |
| Xuất 10.000 hồ sơ × 16 trường ra XLSX | Tính năng mới → 2.588,2 | Tính năng mới → 2.962,1 |

Thời gian CPU trung vị khi kiểm tra 38 mẫu từ đầu là 406,2 → 390,6 ms, khi xuất DOCX là 710,9 → 703,1 ms và khi xuất toàn bộ XLSX là 2.500,0 ms trên bản mới. Đỉnh working set của tiến trình benchmark là 334,7 → 337,1 MiB. CPU đo trên tiến trình benchmark nên hàng khởi động tiến trình con chỉ có số đo thời gian thực.

Trong lượt đo này, các bước kiểm tra và xuất Word có mức thay đổi nhỏ. Khởi động từ mã nguồn và tìm kiếm chậm hơn ở trung vị. Kết quả chưa cho thấy tốc độ tăng đồng đều.
