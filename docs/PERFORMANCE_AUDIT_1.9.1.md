# Rà soát hiệu năng Word Support 1.9.1

Đo trên Windows 11 x64, Python 3.15.2 và Qt offscreen, với kho, mẫu và kết quả tổng hợp trong thư mục tạm. Baseline lấy từ cây làm việc 1.9.1 trước các chỉnh sửa hiệu năng, bao gồm các thay đổi đã có. Baseline đạt 176 kiểm thử và bài smoke PySide6. Công cụ đo gồm `perf_counter`, `process_time`, `cProfile`, `tracemalloc`, `-X importtime` và peak working set của Windows.

## Kết quả trước và sau

Thời gian tính theo trung vị và p95, đơn vị ms. Khởi động tính từ lúc tạo tiến trình đến khi cửa sổ chính được hiển thị và xử lý lượt sự kiện đầu tiên. Đây là số đo tổng hợp trên một máy. Các lượt baseline chạy cùng một số tác vụ kiểm thử, nên mức chênh lệch nhỏ có thể do tải hệ thống.

| Tác vụ | Trước · trung vị / p95 | Sau · trung vị / p95 |
| --- | ---: | ---: |
| Mở cửa sổ chính với 10.000 hồ sơ | 1.427,7 / 1.954,3 | 521,0 / 581,2 |
| Lọc danh sách 10.000 hồ sơ | 1,9 / 3,3 | 1,8 / 3,5 |
| Đọc JSON 10.000 hồ sơ | 61,6 / 67,0 | 60,5 / 62,9 |
| Ghi toàn bộ JSON 10.000 hồ sơ | 59,9 / 72,4 | 59,9 / 73,0 |
| Xem trước CSV 5.000 dòng | 23,1 / 41,8 | 22,6 / 43,9 |
| Đọc và kiểm tra 38 mẫu Word | 398,7 / 446,7 | 379,2 / 415,6 |
| Nạp lại danh sách 38 mẫu với cache | 7,4 / 8,7 | 4,8 / 5,8 |
| Kiểm tra dữ liệu trước khi xuất 38 mẫu | 7,7 / 9,1 | 7,4 / 9,0 |
| Cập nhật quy tắc khi sửa trường bắt buộc, 38 mẫu | 0,2 / 0,4 | 0,2 / 0,3 |
| Xuất lô 38 mẫu Word | 1.867,4 / 2.039,6 | 713,2 / 760,3 |
| Xuất 12 mẫu gán hai hồ sơ | 614,2 / 1.074,1 | 227,1 / 279,8 |
| Studio phân tích một mẫu có 2.000 thẻ | 58,3 / 70,9 | 23,4 / 24,7 |
| Lọc danh mục 1.000 trường trong Form Designer | 3,921 / 4,211 | 0,427 / 0,584 |
| Xuất Excel 10.000 hồ sơ × 16 trường | 2.454,8 / 2.929,0 | 2.432,6 / 2.567,4 |

Peak working set của bài đo tổng hợp giảm từ 499,0 xuống 373,8 MiB. Bài đo riêng của Studio giảm từ 207,1 xuống 83,9 MiB. Thời gian CPU trung vị khi xuất 38 mẫu giảm từ 1.781,2 xuống 640,6 ms. Ghi JSON và xuất Excel có trung vị gần như ổn định qua các lượt đo.

Phép đo `tracemalloc` khi xuất một DOCX có 120 đoạn ghi nhận đỉnh cấp phát Python từ 128,1 xuống 2,5 MiB. Khi chỉ đổi nội dung ngoài CCCD trong một kho 10.000 hồ sơ, phép đo riêng bước kiểm tra CCCD trên cùng tiến trình lần lượt là 70,329 ms với kiểm tra toàn kho và 0,003 ms với kiểm tra theo hồ sơ. Thời gian này chưa bao gồm ghi JSON.

## Rà soát theo chức năng

| Phạm vi | Kết quả và điểm cần theo dõi |
| --- | --- |
| Khởi động, Qt Widgets, QSS | `python-docx` từng mất khoảng 121 ms khi import và được nạp trước cửa sổ chính. Đã dời import đến lúc cần đọc Word. Studio, Form Designer và Excel được nạp theo thao tác. Kho JSON và danh sách hồ sơ được chuẩn bị trước khi cửa sổ chính hiển thị. |
| Field Registry và Field Manager | `Templates/Các trường.docx` là nguồn khai báo của ứng dụng. JSON giữ ID ổn định, alias, tham chiếu lịch sử, kiểu và quy tắc. Cache dùng siêu dữ liệu tệp để bỏ qua lượt đọc, rồi đối chiếu digest khi tệp đổi dấu thời gian. Đồng bộ alias CCCD cập nhật tìm kiếm và ô nhập đang mở. Kiểm thử bao phủ tệp lỗi, mất nguồn, xung đột khi ghi và khôi phục cấu hình. |
| Form Designer và Form Renderer | Điểm nóng khi tìm kiếm là chuẩn hóa lại toàn bộ tên và alias theo mỗi truy vấn. Đã chuẩn hóa khi dựng danh mục và chỉ cập nhật hàng đổi trạng thái hiển thị. Giao diện hai cột dùng hàng Qt và delegate ở chế độ thiết kế. Preview và hồ sơ thực dùng chung hàm dựng ô, giữ các ô có thể tái sử dụng. Kiểm thử bao phủ kéo thả, undo/redo, nhập thử, thuộc tính nâng cao và cấu hình theo phạm vi. |
| Hồ sơ và vụ việc, vụ án | Profiling phát hiện 320.000 lượt nhận diện trường CCCD khi mở kho tổng hợp. Đã cache có giới hạn kết quả chuẩn hóa và giảm phạm vi kiểm tra trùng khi lưu một hồ sơ. Luồng nhập lô tiếp tục kiểm tra toàn bộ thay đổi. Kiểm thử bao phủ CCCD trùng từ kho cũ, liên kết hồ sơ theo ID, vai trò, xóa và phục hồi. |
| Quản lý biểu mẫu, bộ mẫu và cache | Cache báo cáo theo đường dẫn tương đối và phiên bản tệp. Tái sử dụng đường dẫn gốc đã xác minh trong từng lô kiểm tra. Khi Studio lưu hoặc khi yêu cầu kiểm tra lại một mẫu, chỉ phân tích mẫu liên quan. Làm mới danh mục duyệt cây để phát hiện mẫu và nhóm thêm, bớt hoặc đổi tên. Kiểm thử xác nhận cache bỏ qua các mẫu ổn định và loại bỏ mục đã xóa. |
| Placeholder Parser, formatter và validation | Kiểm tra cú pháp, chuẩn hóa dữ liệu và lỗi theo vị trí dùng chung giữa preflight và xuất. Trình kiểm tra khi nhập đã lập chỉ mục phụ thuộc để cập nhật theo trường. Đo trên 38 mẫu cho thấy chi phí xử lý thay đổi trường khoảng 0,2 ms. Kiểm thử bao phủ thẻ phân mảnh, ngày, định dạng, tên cũ, lỗi cấu trúc và trường bắt buộc. |
| Template Studio và Edit Mode | Đã dùng chung bộ đọc bản chụp có giới hạn cho luồng mở và khôi phục. Kiểm thử và smoke bao phủ xem trước, tìm và ánh xạ, lưu phiên bản, đối chiếu tệp gốc đã đổi và lỗi chuyển đổi. Bài đo Edit Mode dùng tài liệu tổng hợp có 2.000 thẻ trên một đoạn. |
| Word Merge và Multi-Record Merge | Bản chụp cấp phát theo kích thước tệp thực, kiểm tra giới hạn 128 MiB và phát hiện thay đổi kích thước trong lúc đọc. Luồng xuất tiếp tục băm đúng dữ liệu đem phân tích, thực thi preflight và ghi từng tệp qua tệp tạm. Kiểm thử bao phủ gán nguồn, lỗi từng mẫu, phép dừng và trường hợp tệp thay đổi sau preflight. |
| Excel/CSV, kho và cấu hình | Kiểm tra luồng ghép cột, giới hạn nhập, số 0 đầu, xuất Excel dạng streaming, cập nhật tệp có sẵn và rollback khi có xung đột. Kho JSON ghi nguyên tử sau đối chiếu phiên bản, giữ các trường dữ liệu cũ. Ghi kho vẫn tuần tự hóa toàn bộ JSON để giữ cơ chế hiện tại. |
| Sao lưu, khôi phục, tác vụ nền và chẩn đoán | Kiểm tra các luồng sao lưu và phục hồi kho, cấu hình form, danh mục và vai trò trong vụ. Xuất Word và các tác vụ I/O dài dùng executor hiện có với tiến độ và hủy ở điểm kiểm tra phù hợp. Bài smoke xác minh hành vi ở mức giao diện trên kho giả lập. |

## Xác minh

178 kiểm thử và bài smoke PySide6 đạt. Chạy `main.py --workspace … --diagnostics …` trên workspace tổng hợp cũng đạt các kiểm tra kho, khóa ghi, Word, Excel, nhập theo mã, Multi-Record Merge, Template Studio và Form Designer.

Phân tích AST của 63 module Python trong `src` ghi nhận 233 liên kết import nội bộ ở cấp module và không phát hiện chu trình ở các liên kết này. `pip check` xác nhận các phụ thuộc đã cài tương thích.

### Kết quả kiểm tra dữ liệu dự án

Đọc được kho gồm 34 hồ sơ, 2 vụ việc hoặc vụ án, 1 bộ mẫu, 1 bố cục đang dùng và danh mục 25 trường. So sánh digest của 52 tệp kho, cấu hình và DOCX trước và sau lượt kiểm tra xác nhận nội dung trùng khớp.

Trong 49 mẫu DOCX, có 43 mẫu hợp lệ, 4 mẫu có cảnh báo và 2 mẫu có lỗi cú pháp thẻ. Có thêm 2 mẫu DOC.

- `2. Bắt tạm giam/TG1A - Danh sách giao, nhận trại.docx` thiếu một dấu ngoặc đóng ở bảng 1, hàng 3, cột 6, đoạn 1.
- `2. Bắt tạm giam/TG3- Phiếu khám sức khỏe.docx` có hai thẻ thiếu dấu ngoặc đóng ở đoạn 12.

Lệnh đo lại từ thư mục dự án

```powershell
.\.venv\Scripts\python.exe -m scripts.benchmark_performance
.\.venv\Scripts\python.exe -m scripts.benchmark_performance --word-merge
.\.venv\Scripts\python.exe -m scripts.benchmark_performance --studio-dense
.\.venv\Scripts\python.exe -m unittest discover -s tests
.\.venv\Scripts\python.exe -m scripts.smoke_pyside
```
