# Word Support 1.6.0 Windows Portable x64

## Gói phát hành

- [ZIP Portable](../dist/Portable-1.6.0-20261219T072220Z-iccxhkkj/Word_Support_v1.6.0_Windows_x64_Portable.zip) · [SHA-256](../dist/Portable-1.6.0-20261219T072220Z-iccxhkkj/Word_Support_v1.6.0_Windows_x64_Portable.zip.sha256)
- [Thư mục Portable](../dist/Portable-1.6.0-20261219T072220Z-iccxhkkj/Word_Support_v1.6.0) · [Word_Support.exe](../dist/Portable-1.6.0-20261219T072220Z-iccxhkkj/Word_Support_v1.6.0/Word_Support.exe)
- [Báo cáo runtime](../dist/Portable-1.6.0-20261219T072220Z-iccxhkkj/RUNTIME_TESTS.json) · [Nhật ký build](../dist/Portable-1.6.0-20261219T072220Z-iccxhkkj/BUILD_LOG.txt)
- [Giao diện rộng](../dist/Word-Support-1.6.0-evidence/giao-dien.png) · [Giao diện thu gọn](../dist/Word-Support-1.6.0-evidence/giao-dien-thu-gon.png) · [Hộp thoại chi tiết](../dist/Word-Support-1.6.0-evidence/chi-tiet-kiem-tra.png)
- [Icon PNG 1024×1024](../src/ui_pyside/app_icon.png) · [SVG](../src/ui_pyside/app_icon.svg) · [ICO](../src/ui_pyside/app_icon.ico)

Gói PyInstaller onedir chứa runtime và plugin Qt để chạy ngoại tuyến. Gói có kho hồ sơ rỗng và thư mục `Templates` cạnh EXE. Các phiên bản cũ, hồ sơ thật và biểu mẫu gốc trong thư mục làm việc được giữ nguyên. Khi nâng cấp, dùng bản sao của `Templates`, `data.json` và `settings.ini` theo [hướng dẫn nâng cấp](RELEASE_GUIDE.md).

## Giao diện và lỗi đã xử lý

- **Thông tin hồ sơ.** Hai cách sắp xếp dùng cùng định danh và giá trị trường. Chế độ nghiệp vụ ưu tiên sáu nhóm theo thứ tự nhập liệu. Chế độ theo mẫu giữ trình tự đoạn văn và bảng của một tài liệu. Khi chọn nhiều mẫu, trường trùng định danh hiện một lần và các trường còn lại giữ thứ tự tương đối khi thêm mẫu. Trường chưa phân loại theo thứ tự mẫu, còn các giá trị đã nhập hoặc lưu vẫn có thể truy cập khi bỏ chọn mẫu.
- **Bố cục.** Dùng hai cột khi nhãn và ô nhập đủ chỗ, ưu tiên các cặp liền kề như Giờ/Phút và CCCD/Ngày cấp CCCD. Ô dài dùng toàn bộ chiều rộng, gồm các ô nhiều dòng cho địa chỉ, nội dung và ghi chú. Sửa lỗi ô nhập bị cắt theo chiều dọc ở một số kích thước. Thay đổi bố cục hoặc cập nhật validation dùng lại ô nhập hiện có và giữ focus, con trỏ và dữ liệu. Vùng hồ sơ dùng QSplitter, vùng biểu mẫu giữ tay kéo và khả năng tách cửa sổ của QDockWidget.
- **Cây biểu mẫu.** Cột trạng thái rộng 32 px logic, chỉ vẽ một chấm 9 px. Nhấp một lần hoặc nhấn Enter để kiểm tra một mẫu và mở hộp thoại cũ. Màu, tooltip và mô tả trợ năng lấy từ báo cáo kiểm tra. Kiểm tra dùng lại cache khi dấu thời gian và kích thước tệp còn khớp. Cột tên giãn theo panel và cắt dấu ba chấm, tooltip chứa tên lẫn đường dẫn. Danh sách đã chọn dùng đường dẫn làm định danh để phân biệt các mẫu trùng tên trong nhiều cấp thư mục.
- **Icon.** Dùng cùng thiết kế cho ứng dụng và EXE, với AppUserModelID ổn định. Tệp ICO có 16, 24, 32, 48, 64, 128 và 256 px.

## Kiểm thử đã thực hiện

| Phạm vi | Kết quả |
| --- | --- |
| Mã nguồn | 95 kiểm thử `unittest` đạt. Kiểm tra nguồn PySide6 tại Qt scale 100%, 125%, 150% và 200%. |
| Hồ sơ và giao diện | Kiểm tra JSON cũ, lưu hồ sơ, dữ liệu nhiều dòng, chuyển thứ tự, khử trùng định danh, giữ bản nháp, giữ focus, Tab, tên dài, nhóm sâu, bộ biểu mẫu, tìm kiếm, đồng bộ checkbox, màu trạng thái, tooltip, chọn hủy tác vụ, sao lưu và phục hồi. |
| Word, Validation và Excel | Kiểm tra cấu hình trường bắt buộc, Template Validator, ngày thiếu thành phần, biểu thức thời gian, nhập Excel/CSV, cập nhật Excel liên kết, xuất Word và xuất toàn bộ XLSX. Đối chiếu 22 formatter trong bộ phân tích và trong DOCX mở lại. |
| EXE từ ZIP | Chạy native trên Windows 11 x64 build 26200 và khởi chạy bằng shortcut. Di chuyển cả gói sang đường dẫn Unicode, dùng thư mục khởi chạy khác, tạo lại `Templates`, kiểm tra hồ sơ cũ, thiết lập, kho dữ liệu độc lập, tệp bị khóa và JSON lỗi. |
| Biểu mẫu ngoài EXE | Trên cùng tiến trình EXE, thêm mẫu vào thư mục con, nhấn F5, chọn mẫu, thay placeholder, nhấn F5, nhập và lưu hồ sơ, xuất lại Word. Mở DOCX và xác nhận nội dung “Nguyễn Thử”. Đổi tên và xóa mẫu ngoài EXE, sau đó làm mới thành công. Kiểm thử ZIP cũng phát hiện mẫu hỏng, tệp tạm và mẫu đặt sâu 10 cấp. |
| Chấm trạng thái trên EXE | Nhấp một lần vào chấm của mẫu lỗi bằng kiểm thử UI Automation. Hộp thoại chi tiết mở và số mẫu được chọn vẫn bằng 0. |
| Icon | So từng ảnh trong tài nguyên PE với ICO đóng gói, xác nhận icon nhỏ/lớn trên cửa sổ native và lấy được cả hai qua Windows Shell. |

## Benchmark

Đo trên Windows 11, CPython 3.15.2 với dữ liệu giả lập. Các số thời gian là trung vị, đơn vị ms. Mốc 1.5.0 của bài đo tổng hợp được chạy lại từ mã nguồn gốc để đối chiếu vì lần đo ban đầu có chênh lệch lớn ở cả luồng xuất và luồng đọc kho. Kết quả từng lần được lưu trong [lần đo ban đầu](../dist/field-layout-before.txt), [lần đo lại 1.5.0](../dist/field-layout-before-repeat.txt) và [lần đo 1.6.0](../dist/field-layout-after.txt).

| Tác vụ | 1.5.0 | 1.6.0 |
| --- | ---: | ---: |
| Khởi động ứng dụng từ mã nguồn | 448,2 | 418,5 |
| Đọc kho 10.000 hồ sơ | 65,0 | 61,7 |
| Tạo form 14 trường, chạy xen kẽ | 9,6 | 7,0 |
| Đổi lựa chọn giữa 19 và 38 mẫu, chạy xen kẽ | 2,3 | 1,7 |
| Quét và kiểm tra 38 mẫu, cache lạnh | 409,4 | 426,4 |
| Quét 38 mẫu, cache còn hiệu lực | 9,0 | 7,7 |
| Kiểm tra một mẫu | 8,7 | 8,8 |
| Kiểm tra trước khi xuất 38 mẫu | 8,2 | 8,6 |
| Cập nhật validation khi nhập | 0,2 | 0,2 |
| Xuất Word 38 mẫu | 742,1 | 800,4 |
| Xuất Excel 10.000 hồ sơ × 16 trường | 2.528,8 | 2.733,8 |
| RAM đỉnh của bài đo tổng hợp, MiB | 362,4 | 360,2 |
| Khởi động cửa sổ EXE | 569 | 508 |
| RAM của EXE mới mở, MiB | 94,2 | 94,4 |

Ở bài đo giao diện xen kẽ, p95 tạo form là 13,9 → 12,8 ms và p95 đổi lựa chọn là 3,3 → 2,1 ms. RAM đỉnh của bài đo giao diện là 107,9 → 108,0 MiB. [Log đo giao diện xen kẽ](../dist/field-layout-ui-paired.txt)

Bài đo tổng hợp có lần xuất Word và Excel chậm hơn khoảng 8%. Trong bài đo dịch vụ xen kẽ, xuất 8 Word đạt 165,84 → 166,22 ms và xuất 1.000 hồ sơ Excel đạt 86,13 → 81,17 ms. Mã dịch vụ xuất được giữ nguyên. Các phép đo theo lô và xen kẽ dùng kích cỡ khác nhau. [Log đo dịch vụ xen kẽ](../dist/field-layout-engine-paired.txt)

## Mục chưa xác minh trực quan

- Máy thử có Python. Bản EXE được kiểm tra khi PATH chỉ chứa thư mục hệ thống Windows. Chưa chạy trên máy riêng chưa từng cài Python.
- Windows Shell trả về icon của EXE và cửa sổ cung cấp icon native. Desktop thử nghiệm không cung cấp Taskbar để đối chiếu hình ảnh trên Taskbar, Alt+Tab hoặc trong cửa sổ Explorer. Các ảnh giao diện trong báo cáo dùng bản chạy từ mã nguồn với dữ liệu giả lập.
- Kiểm thử thay DOCX bằng tệp được tạo từ dữ liệu tổng hợp. Chưa thao tác trực tiếp trong Microsoft Word. Khi sửa mẫu bằng trình soạn thảo, dùng F5 hoặc nhấp chấm kiểm tra mẫu để cập nhật kết quả.

## Tệp đã thay đổi

- Giao diện và kiểu hiển thị. `src/ui_pyside/field_order.py`, `window.py`, `appearance.py`, `template_tree.py`, `templates.py`, `selected_templates.py`, `icons.py`.
- Icon. `src/ui_pyside/app_icon.svg`, `app_icon.png`, `app_icon.ico`; bỏ `word_support.ico`.
- Build và kiểm thử. `Word_Support.spec`, `VERSION`, `scripts/smoke_pyside.py`, `scripts/check_portable.py`.
- Tài liệu. `CHANGELOG.md`, `docs/RELEASE_GUIDE.md` và báo cáo này.
