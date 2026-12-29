# Cấu hình trường nhập

## Sử dụng

1. Mở **Hồ sơ → Cấu hình trường nhập…** hoặc **Dữ liệu → Thiết kế giao diện nhập liệu…**. Với một mẫu cụ thể, mở **Biểu mẫu → Thiết kế trường nhập của mẫu…** hoặc bấm **Trường nhập…** trong Template Studio.
2. Chọn phạm vi **Dùng chung**, **Hồ sơ cá nhân**, **Bộ biểu mẫu** hoặc **Biểu mẫu Word**, rồi chọn **Cấu hình** cần sửa. Với phạm vi bộ hoặc mẫu Word, chọn cả tên bộ hoặc tên mẫu.
3. Tìm trường theo tên hoặc alias và tích để đưa vào bảng. Có thể tích theo nhóm. **Chọn tất cả** và **Bỏ chọn** áp dụng cho toàn bộ danh mục, kể cả các mục đang bị lọc. Dùng **Gợi ý từ mẫu** để thêm trường từ các biểu mẫu đã đọc.
4. Kéo thả trường để đổi thứ tự hoặc chuyển nhóm. Dùng **Alt+↑** và **Alt+↓** để di chuyển hàng đang chọn. Menu bánh răng trên hàng nhóm dùng để đổi tên, đổi số cột, di chuyển và xóa nhóm. Khi xóa nhóm có trường, chọn chuyển các trường sang nhóm khác hoặc bỏ khỏi bố cục.
5. Chỉnh **Kiểu nhập**, **Độ rộng** và **Bắt buộc** ngay trên bảng. Ô bắt buộc có dấu chọn một phần khi yêu cầu đến từ mẫu Word. Mở **Thuộc tính…** hoặc nhấp đúp tên trường để chỉnh nhãn, vị trí chi tiết, giá trị mặc định hay quy tắc bổ sung. Để thử CCCD, chọn **Chỉ chứa chữ số**, nhập **12**, rồi nhập thử 11 chữ số trong tab **Kiểm tra**. Bấm **Lưu** trong hộp thoại để ghi nhận vào bản thiết kế đang chỉnh.
6. Mở **Xem trước** để nhập thử. Với mẫu nhiều hồ sơ, chọn **Tất cả hồ sơ** hoặc một vai trò. Trở lại bảng bằng **Sắp xếp**. Bật **Quản lý → Dùng cho phạm vi này** rồi bấm **Lưu cấu hình** để áp dụng. Có thể lưu nhiều cấu hình, với tối đa một cấu hình được kích hoạt cho mỗi phạm vi.
7. Mở **Quản lý** để tạo, đổi tên, đổi phạm vi của cấu hình hiện tại, nhân bản, xóa, trao đổi JSON hoặc khôi phục mặc định. Cấu hình nhập được lưu thành bản riêng. Với trường chưa tìm được theo ID hoặc tên chuẩn, chọn trường để ánh xạ hoặc giữ tham chiếu để kiểm tra sau. Để quay về giao diện nhập dự phòng, bỏ chọn **Dùng cho phạm vi này** trên cấu hình đang dùng rồi lưu.

Khi chọn kiểu **Lựa chọn**, nhập mỗi giá trị một dòng ở **Thuộc tính → Chung → Danh sách lựa chọn**. Để trống nếu muốn dùng danh sách từ **Danh mục trường**. Với ngày tháng, nhập `25012001` để hiển thị `25/01/2001`.

## Kiến trúc và tương thích

| Thành phần | Trách nhiệm |
| --- | --- |
| [Field Registry](FIELD_REGISTRY.md) | Đọc `Templates/Fields.docx`, giải tên và alias theo mã trường ổn định, phát tín hiệu khi danh mục đổi |
| [Kho bố cục](../src/services/form_layout.py) | Đọc và ghi `config/forms/layouts.json` theo lược đồ phiên bản 1. Khóa ghi, thay tệp nguyên tử, giữ bản `.bak` gần nhất. Tệp lưu các tham chiếu trường và tùy chọn bố cục |
| [Form Designer](../src/ui_pyside/form_designer.py) | Điều phối hai vùng, danh mục checkbox, bảng kéo thả, hộp thoại thuộc tính, undo/redo, xem trước và trao đổi cấu hình |
| [Form Renderer](../src/ui_pyside/form_renderer.py) | Dùng chung cách tạo ô nhập, liên kết giá trị dạng chuỗi và xếp lưới thích ứng giữa xem trước và màn hình hồ sơ |
| [Kiểm tra trước khi xuất](../src/services/template_validation_service.py) | Kết hợp quy tắc Form Designer với Field Registry và quy tắc Word, kể cả khi từng vai trò lấy dữ liệu từ hồ sơ khác nhau |
| [Bản sao lưu](../src/services/backup_service.py) | Đóng gói và kiểm tra cấu hình cùng danh mục trường, hồ sơ và biểu mẫu |

Bố cục ưu tiên mẫu cụ thể, bộ đang áp dụng, hồ sơ cá nhân, rồi cấu hình chung. Nếu chọn nhiều mẫu, trường trùng dùng bố cục của mẫu đầu theo thứ tự đường dẫn. Mỗi mẫu vẫn được kiểm tra bằng các quy tắc có hiệu lực cho mẫu đó. Trường Word cần thêm và dữ liệu cũ ngoài bố cục được hiển thị ở phần bổ sung. Khi kho cấu hình vắng mặt hoặc không hợp lệ, ứng dụng dùng giao diện nhập hiện có.

Hồ sơ lưu theo khóa dữ liệu hiện có. Đổi nhãn hoặc kéo thả giữ nguyên placeholder, liên kết Excel và giá trị đang nhập. Người dùng có thể lưu hồ sơ nháp trước khi hoàn tất kiểm tra. CCCD và các định danh vẫn dùng chuỗi. Có thể để trống trường ngày. Nội dung nhập thử nằm trong cửa sổ xem trước, theo từng vai trò.

## Kiểm thử và hiệu năng

Xem [báo cáo giao diện hai vùng](FORM_DESIGNER_TWO_PANE.md) để đối chiếu kết quả mới nhất. Bảng dưới ghi lại phép đo ở đợt triển khai Form Designer ban đầu.

Bộ 174 kiểm thử mã nguồn bao gồm lưu và mở lại cấu hình, phiên bản lược đồ, kiểm tra tham chiếu, đổi tên phạm vi, sao lưu và khôi phục, bố cục từ một đến ba cột, hoàn tác, làm lại, dữ liệu ngày rỗng, số 0 đầu, bản nháp, hai vai trò trong xem trước và kiểm tra trước khi xuất Word. Bài kiểm thử Template Studio đối chiếu trường bắt buộc bằng Field Registry để tương thích với định danh ổn định trong kho. Kiểm tra giao diện bổ sung xác nhận thao tác thả trường vào nhóm, ánh xạ tên khi nhập JSON từ kho khác và hoạt động ở DPI 100%, 125%, 150% và 200%.

Đo trên Windows bằng Qt offscreen với 30 hồ sơ, 120 trường và 3 mẫu tổng hợp. Số thời gian là trung vị. Hai cột đo chung một mã nguồn với bố cục dự phòng và bố cục đã kích hoạt.

| Thao tác | Bố cục dự phòng | Bố cục đã kích hoạt |
| --- | ---: | ---: |
| Khởi động và quét mẫu | 219,6 ms | 219,1 ms |
| Mở hồ sơ có 120 trường | 5,5 ms | 6,7 ms |
| Chuyển mẫu đã chọn | 10,5 ms | 8,2 ms |
| Dựng lại 120 ô nhập | 121,8 ms | 129,0 ms |
| Mở Form Designer có 120 trường | | 142,5 ms |
| Kiểm tra và xuất 3 tệp Word | 140,5 ms | 142,4 ms |
| Bộ nhớ đỉnh của tiến trình trong cả lượt đo | 319,5 MiB | 316,0 MiB |

Nội dung `word/document.xml` của cả ba đầu ra giống nhau giữa hai chế độ. Với danh mục tổng hợp 1.000 trường, khởi tạo cửa sổ và danh mục mất 25,6 ms trước khi dựng bố cục. Thời gian lọc danh mục có trung vị 2,2 ms qua 20 truy vấn.

## Phạm vi hiện tại

Trình quản lý vụ việc lưu mã vụ, trạng thái và người tham gia theo mô hình riêng. Form Designer áp dụng cho trường của hồ sơ cá nhân và các vai trò được lấy từ hồ sơ đó. Trong luồng Multi-Record đang dùng, mỗi vai trò được gán một nguồn và chỉnh qua hồ sơ tương ứng. Có thể xem trước nhiều vai trò cùng lúc trong Form Designer.

Các điều kiện ẩn hoặc chỉ đọc theo giá trị, nguồn gợi ý phụ thuộc và bố cục cho dữ liệu quản lý vụ việc là các hướng mở rộng sau khi những dữ liệu đó có cơ chế cấu hình tương ứng.
