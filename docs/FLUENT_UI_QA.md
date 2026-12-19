# Nghiệm thu nâng cấp giao diện Word Support

Mốc đối chiếu là commit `f7f2a3707f7c553581a298b71d380c58ab3e0944`. Các lượt kiểm thử và ảnh dùng hồ sơ, thư mục và DOCX tổng hợp trên Windows 11, Python 3.15.2 và PySide6 6.12.0.

## Rà soát và thay đổi

| Khu vực | Trước nâng cấp | Sau nâng cấp |
| --- | --- | --- |
| Cửa sổ | Qt Widgets, danh sách và form trong splitter, cây mẫu trong dock có thể tách | Ba vùng dùng bảng màu Fluent, Segoe UI và biểu tượng outline cục bộ. Vị trí splitter và chiều rộng dock được lưu cùng kích thước cửa sổ. Dock vẫn có thể ẩn, hiện và tách riêng. |
| Menu và thanh công cụ | Các QAction nối trực tiếp vào handler hiện có | Nút Xuất Word nổi bật. Thanh công cụ thêm Xuất cập nhật Excel. Nút Lưu tại form và thanh công cụ dùng cùng QAction. |
| Hồ sơ | Model lọc và sắp xếp theo tên hoặc liên kết Excel | Bộ đếm ở đầu danh sách, nền chọn xanh nhạt, trạng thái hồ sơ mới, đã lưu và chưa lưu lấy từ bản nháp đang mở. |
| Form | Các trường động theo biểu mẫu, có debounce Validation | Form tự chuyển một hoặc hai cột theo chiều rộng, cho trường dài toàn hàng. Các trường còn sử dụng được tái dùng khi đổi mẫu. Tiến độ đếm mỗi trường bắt buộc một lần và xét mọi quy tắc đang áp dụng từ các mẫu đã chọn. |
| Biểu mẫu | Cây, bộ mẫu, bộ lọc và danh sách đã chọn | Cây hiển thị icon thư mục và DOCX, cột kiểm tra có nhãn kèm chấm màu. Dùng × hoặc Delete trên danh sách đã chọn để bỏ chọn theo đường dẫn. Tìm kiếm tạm mở các nhóm khớp và có thể quay lại trạng thái trước khi tìm. |
| Hộp thoại | Các dialog Qt và hộp chọn tệp hệ thống | Các dialog dùng QSS chung. Bảng trường bắt buộc hỗ trợ tìm và chọn hoặc bỏ chọn các dòng đang hiện. Ô tham số và kiểm tra trước lưu tiếp tục dùng quy tắc hiện có. |
| Tác vụ nền | Worker Qt hiển thị tiến trình và hỗ trợ hủy theo từng luồng nghiệp vụ | Giữ đường gọi tác vụ nền. Việc đổi lựa chọn mẫu dùng danh mục đã nạp. Validation khi nhập vẫn chạy theo các trường chịu ảnh hưởng, với debounce 160 ms. |

[Ảnh trước](fluent/truoc.png) · [Ảnh sau](fluent/sau.png)

## Tệp thay đổi

| Tệp | Phạm vi |
| --- | --- |
| [window.py](../src/ui_pyside/window.py) | Bố cục, QAction, trạng thái hồ sơ, tiến độ, form động và liên kết cây mẫu |
| [appearance.py](../src/ui_pyside/appearance.py) | Bảng màu sáng và tối, QSS dùng chung và cập nhật thuộc tính widget |
| [icons.py](../src/ui_pyside/icons.py) | Biểu tượng vẽ bằng Qt và cache cho nhiều DPI |
| [record_model.py](../src/ui_pyside/record_model.py) | Vai trò DecorationRole cho biểu tượng hồ sơ trên model hiện có |
| [template_tree.py](../src/ui_pyside/template_tree.py) | Trình bày nhãn và chấm màu kiểm tra với delegate |
| [selected_templates.py](../src/ui_pyside/selected_templates.py) | Nút bỏ chọn trên từng dòng và phím Delete |
| [required_fields.py](../src/ui_pyside/required_fields.py) | Tìm và đánh dấu theo các dòng hiển thị trong bảng cấu hình |
| [smoke_pyside.py](../scripts/smoke_pyside.py) | Hồi quy trạng thái cây, bỏ chọn chuột và bàn phím, cấu hình và tiến độ thực tế |

## Kiểm thử và đối chiếu

| Nhóm | Kết quả |
| --- | --- |
| Hồ sơ | Mở kho cũ, tạo/lưu/sửa/xóa, tìm/lọc/sắp xếp, chuyển hồ sơ và hủy chuyển để giữ bản nháp. |
| Biểu mẫu | Cây tới 10 cấp, trùng tên tệp khác thư mục, chọn cha và trạng thái một phần, lọc/tìm/làm mới, bộ mẫu, mở chi tiết lỗi, cấu hình bắt buộc và bỏ chọn từng dòng. |
| Form, formatter và Validation | Kiểm tra trường động, số 0 đầu, biến hệ thống, phụ thuộc, các điều kiện định dạng và formatter bằng unittest. Smoke test xác nhận một trường chung giữa hai mẫu được tính một lần, tiến độ cập nhật từ 0% đến 100% và xung đột quy tắc vẫn đi qua luồng hiện có. |
| Word và Excel | Nhập CSV/XLSX, tạo mẫu Excel, cập nhật tệp đích, xuất toàn bộ kho, xuất Word đơn và hàng loạt, xử lý ghi trùng và hủy tác vụ. Hai DOCX và một XLSX của cùng bộ dữ liệu khớp từng phần XML trong `word/` và `xl/`, gồm nội dung và định dạng. Metadata của gói được bỏ qua. |
| Giao diện | 95 unittest đạt. Smoke test PySide6 ở 100%, 125%, 150% và 200%. Kiểm tra bố cục ở kích thước tương đương 1366×768 và Full HD với DPI mô phỏng bằng Qt. Kiểm tra sáng, tối, theo hệ thống, tooltip, tên mẫu dài và thao tác bằng chuột hoặc bàn phím. Kiểm tra thêm F6, Shift+F6, Ctrl+N và Ctrl+S ở bố cục hẹp. |
| Tác vụ nền và dữ liệu | Smoke test xác nhận nút hủy thực sự kết thúc bước chuẩn bị, sao lưu/khôi phục giữ cấu hình cũ. Các module lưu trữ, xuất, nhập, formatter, parser và validator giữ cùng mã nguồn tại mốc đối chiếu. |

## Hiệu năng

Thời gian là trung vị. Khởi động đo xen kẽ 12 lượt mỗi phiên bản, với 10.000 hồ sơ. Các phép đo còn lại chạy theo hai đợt trên cùng máy, tối đa 7 lượt mỗi tác vụ. Đợt đo toàn bộ có tải hệ thống khác nhau, thể hiện rõ ở tốc độ đọc JSON dù mã lưu trữ giữ nguyên.

| Tác vụ | Trước | Sau |
| --- | ---: | ---: |
| Khởi động tiến trình và hiện cửa sổ, đo xen kẽ | 528,8 ms | 546,4 ms |
| Đọc 10.000 hồ sơ từ JSON | 276,0 ms | 86,6 ms |
| Tìm trong 10.000 hồ sơ | 17,0 ms | 3,0 ms |
| Mở hồ sơ có 40 trường | 53,6 ms | 11,7 ms |
| Dựng form 40 trường | 116,8 ms | 80,1 ms |
| Chọn hoặc bỏ chọn 38 mẫu | 83,1 ms | 20,1 ms |
| Quét 38 DOCX khi chưa có cache | 1.998,0 ms | 589,8 ms |
| Quét 38 DOCX với cache | 11,4 ms | 10,7 ms |
| Cập nhật Validation khi sửa một trường có trong 38 mẫu | 0,2 ms | 0,5 ms |
| Xuất 38 Word | 1.048,0 ms | 1.081,9 ms |
| CPU trung vị khi xuất 38 Word | 968,8 ms | 1.000,0 ms |
| Xuất Excel 10.000 hồ sơ × 16 trường | 4.447,1 ms | 3.745,5 ms |
| Working set đỉnh của tiến trình đo | 333,1 MiB | 340,2 MiB |

Khởi động chậm thêm 17,6 ms trong phép đo xen kẽ. Chi phí cập nhật Validation vẫn dưới 1 ms ở trung vị, ngoài khoảng debounce 160 ms vốn có. Chênh lệch giữa hai đợt đo tác vụ nặng chỉ phản ánh số đo trên máy thử.

## Phạm vi nghiệm thu và quay lui

- Ở độ phân giải tương đương 1366×768 và 200%, form dùng một cột. Vùng biểu mẫu có thanh cuộn riêng để tới danh sách đã chọn và nút xóa. Kiểm tra DPI dùng cấu hình mô phỏng của Qt trên một máy Windows 11. Chưa có lượt kiểm tra Windows 10 hoặc chuyển cửa sổ giữa hai màn hình vật lý có DPI khác nhau.
- Cài đặt hiển thị lưu trong QSettings, cùng thiết lập kích thước hiện có. Muốn quay lui, chạy bản Portable trước nâng cấp hoặc dựng mã tại `f7f2a37`. Dùng mục **Dữ liệu → Tạo bản sao lưu** trước khi chuyển bản. Quy trình khôi phục kho nằm trong [hướng dẫn phát hành](RELEASE_GUIDE.md#sao-lưu-nâng-cấp-và-quay-lui).
- QSS nằm trong module Python và icon dùng trình vẽ Qt, nên bản Windows tiếp tục đóng gói qua spec hiện tại. Đợt build QA dùng wheelhouse và cache nguồn cục bộ, đóng gói kho trống và thư mục Templates ngoài EXE. Kịch bản kiểm tra giải nén chạy EXE với kho giả lập.
- Bản Portable 1.4.0 QA đã qua kiểm tra mã nguồn, giải nén ZIP, khởi chạy EXE và mở qua shortcut. Kết quả nằm trong thư mục QA `dist/QA-Portable-1.4.0-20261219T065625Z-hkc8tnjq`. Bản đang sử dụng vẫn ở thư mục phát hành trước đó.
