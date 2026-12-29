# Field Registry trong Word Support

## Kiến trúc

Trước đây Word Support đọc danh sách placeholder trong `Các trường.docx` cùng lúc quét thư mục biểu mẫu. Hồ sơ, cài đặt trường bắt buộc, Template Studio và Excel ghép dữ liệu theo tên trường. Cách này chưa có mã ổn định, nên việc đổi tên trong Word không thể tự giữ liên kết với cấu hình cũ.

Field Registry giữ danh sách trường chuẩn, mã ổn định, tên cũ, alias, nhóm, thứ tự, kiểu và quy tắc kiểm tra. Tài liệu `Templates/Các trường.docx` khai báo danh sách, tên, nhóm và thứ tự. Kho chỉ có `Fields.docx` tiếp tục dùng tệp đó. Nếu có cả hai, ứng dụng đọc `Các trường.docx` ở thư mục gốc. Khi nâng cấp kho có cả hai tệp, giữ bản sao của cả hai và xem lại thay đổi trong **Dữ liệu → Danh mục trường**. Tài liệu trùng tên trong thư mục con được xử lý như biểu mẫu thông thường.

| Thành phần | Dữ liệu quản lý |
| --- | --- |
| `Templates/Các trường.docx` | Trường được khai báo, tên hiển thị, nhóm, thứ tự và kiểu có thể khai báo trong bảng Word |
| `config/field_registry.json` | Phiên bản cấu trúc, mã trường, bản khai báo hợp lệ gần nhất, alias và thuộc tính nâng cao |
| `Backups/field_registry.previous.json` | Bản Registry trước thay đổi gần nhất |
| `data.json` | Giá trị hồ sơ, vụ việc, các bộ biểu mẫu và cấu hình nhập liệu, kiểm tra theo mẫu |

Word Support đọc trực tiếp DOCX. Bộ đọc dùng cùng parser với Word Merge để nhận diện formatter, biến hệ thống và ngữ cảnh nhiều hồ sơ. Tra cứu dùng tên đã chuẩn hóa Unicode NFC, khoảng trắng và chữ hoa/thường. Registry cảnh báo khai báo trùng và giữ khai báo đầu tiên. Tên chỉ tương tự nhau cần ánh xạ do người dùng xác nhận.

## Đồng bộ và phục hồi

- Ứng dụng theo dõi thư mục gốc và tệp Word. Khi Word lưu, bộ theo dõi đợi 500 ms trước khi đọc ở luồng nền và đăng ký theo dõi lại sau khi tệp được thay thế.
- Thêm trường, đổi nhóm và đổi thứ tự được áp dụng khi tài liệu hợp lệ. Xem kết quả ở **Dữ liệu → Danh mục trường → Xem thay đổi**. Nút **Đồng bộ lại** mở bản xem trước để xác nhận thủ công.
- Nếu lượt đồng bộ có trường bị bỏ, mở **Xem thay đổi** để xác nhận. Với thao tác đổi tên, chọn trường cũ cho tên mới để giữ mã và tên cũ. Trường bị bỏ được đánh dấu **Ngừng sử dụng**.
- Khi DOCX mất, bị khóa hoặc lỗi cú pháp, app báo nguyên nhân và giữ Registry hợp lệ gần nhất. Nếu chưa có Registry, app vẫn nhận trường từ hồ sơ và biểu mẫu hiện có. Có thể bấm **Đồng bộ lại** sau khi sửa hoặc đóng tệp trong Word.
- Cấu hình được thay tệp nguyên tử sau khi kiểm tra phiên bản nguồn, khóa ghi và đối chiếu phiên bản cấu hình. Mục **Khôi phục** dùng bản cấu hình trước. Bản sao lưu `.wsbackup` chứa DOCX và Registry hiện hành nếu đã đồng bộ.

## Phạm vi tích hợp

| Luồng | Hành vi |
| --- | --- |
| Template Studio Import Mode và Edit Mode | Cùng danh sách, tìm theo tên, nhóm và alias. Alias đóng góp gợi ý ánh xạ nhãn. Có thể chọn tên chuẩn, formatter và ngữ cảnh hồ sơ. Danh mục cập nhật khi Studio đang mở. |
| Hồ sơ, vụ việc và vụ án | Hồ sơ tiếp tục lưu giá trị theo khóa hiện có. Registry hỗ trợ đọc tên cũ và tra cứu tên, CCCD, ngày sinh khi các trường này đã được ánh xạ. Liên kết vụ việc và vụ án tiếp tục theo mã hồ sơ. |
| Màn hình cấu hình trường nhập | Form Designer lấy danh mục và alias từ Registry. Bố cục lưu mã trường, thuộc tính trình bày và quy tắc bổ sung trong `config/forms/layouts.json`. Có thể mở tùy chọn nhập liệu cũ từ menu Quản lý. Xem [hướng dẫn Form Designer](FORM_DESIGNER.md). |
| Kiểm tra, bắt buộc và xuất Word | Cảnh báo trường chưa khai báo hoặc ngừng sử dụng trên dấu chấm trạng thái và hộp thoại kiểm tra. Chi tiết phân biệt lỗi formatter, cú pháp, biến hệ thống và nguồn nhiều hồ sơ. Mỗi mẫu lưu tham chiếu ổn định khi cấu hình được chỉnh lại. Quy tắc bắt buộc kiểm tra giá trị gốc trước formatter `default`. |
| Excel và CSV | Excel mẫu ưu tiên thứ tự danh mục và giữ các trường cũ của biểu mẫu đã chọn. Ghép cột dùng tên và alias Registry. Preview báo cột trùng, chưa khai báo hoặc có giá trị sai quy tắc. Xuất toàn bộ hồ sơ giữ các khóa cột đã lưu và xếp trường chuẩn trước. Trường định danh được ghi dạng văn bản. |

Khi phân giải giá trị, khóa chính xác trong hồ sơ được ưu tiên. Registry dùng tên cũ hoặc alias khi chỉ có một khóa tương thích. Nếu hồ sơ chứa nhiều khóa cùng ánh xạ, giá trị của mỗi khóa vẫn được giữ riêng. Không có bước chuyển đổi hàng loạt `data.json`. Tham chiếu cấu hình mới giữ tên dự phòng để có thể tiếp tục đọc khi thiếu file cấu hình Registry.

## Cách bổ sung trường trong Word

1. Mở **Dữ liệu → Danh mục trường → Mở tài liệu Word**.
2. Nhập mỗi trường trên một dòng, trong danh sách Bullet/Numbering hoặc dạng `{{Tên trường}}`. Có thể dùng `{{Ngày sinh | longday}}` hoặc `{{record2.Họ và tên}}`. Hai ví dụ lần lượt khai báo `Ngày sinh` và `Họ và tên`.
3. Dùng style Heading của Word, dòng `Nhóm: Thông tin cá nhân` hoặc dòng `[Thông tin cá nhân]` để bắt đầu nhóm. Tên viết hoa như `CCCD` vẫn là tên trường khi đặt trên một dòng thông thường. Bảng khai báo có tiêu đề `Tên trường`, và có thể thêm cột `Nhóm`, `Kiểu dữ liệu`.
4. Lưu DOCX. Khi đổi tên, đối chiếu trường cũ với tên mới trong bản xem trước rồi xác nhận. Với trường cũ ngoài danh mục, chọn **Thuộc tính / ánh xạ** để gắn làm alias hoặc khai báo tên đó trong Word.
5. Dùng **Thuộc tính / ánh xạ** để cấu hình kiểu, điều kiện, danh sách lựa chọn và mô tả. Ví dụ, chọn kiểu mã định danh và quy tắc chữ số với tham số `12` cho CCCD. Kiểu và quy tắc có thể được cấu hình theo nhu cầu, danh mục không tự đặt tất cả các trường là bắt buộc.

## Portable và giới hạn

Gói cài mới đặt DOCX bên ngoài EXE. Gói cập nhật ứng dụng bỏ các thành phần kho làm việc, gồm `Templates`, `config`, `data.json` và `Backups`, để người dùng giữ tài liệu và cấu hình tại chỗ. Bản QA dùng hồ sơ thử. Registry và các bộ phân giải hoạt động cục bộ.

Repo chưa có Form Designer kéo thả hoàn chỉnh. Đợt này nối cấu hình ô nhập đang có với Registry và cung cấp API trường theo mã cho thiết kế biểu mẫu sau này. Giá trị mặc định của Registry được cung cấp qua metadata cho Form Designer. Formatter `default` của Word và giá trị mặc định theo placeholder trong Studio vẫn có luồng riêng. Đề xuất cho đợt tiếp theo là thêm bố cục theo loại hồ sơ dựa trên `field_id` và dùng metadata để tạo widget, giá trị mặc định và danh sách lựa chọn.

## Kết quả kiểm thử và đo hiệu năng

- Bộ kiểm thử Registry bao phủ danh sách thường, bullet và numbered list, bảng có cột khai báo, Heading, tiếng Việt phân rã Unicode, thẻ qua nhiều run, formatter, biến hệ thống, đồng bộ và đổi tên. Các ca lỗi bao gồm quyền đọc, DOCX hỏng, tệp mất, ghi đồng thời, alias trùng và khôi phục từ sao lưu.
- Bộ kiểm thử mã nguồn đạt 168 ca. Smoke test PySide6 đạt ở 100%, 125%, 150% và 200% DPI.
- Bản QA Portable 1.9.0 đã chạy EXE trên Windows 11 build 26200. Kiểm thử xác nhận di chuyển thư mục ứng dụng, thêm trường vào DOCX cạnh EXE, đọc cấu hình gần nhất khi DOCX bị khóa hoặc mất, giữ nội dung kho cũ và cập nhật ứng dụng với kho dữ liệu riêng. Thời gian mở cửa sổ trong ba lần chạy là 2,411 giây, 0,558 giây và 0,456 giây. Kết quả máy đọc được nằm trong `RUNTIME_TESTS.json` cạnh các gói QA.
- So sánh hai lượt xuất với dữ liệu tổng hợp trên 49 biểu mẫu trong kho. 47 mẫu cho toàn bộ phần XML Word giống nhau. Hai mẫu trả cùng lỗi ở cả hai lượt. Kiểm thử tích hợp riêng đối chiếu XML khi dùng formatter, ngày hệ thống, nguồn nhiều hồ sơ và trường cũ.
- Smoke test Qt mở cả hai chế độ Studio, cập nhật tài liệu Word khi đang nhập, xác nhận ô nhập và bản nháp còn nguyên, và kiểm tra lần đồng bộ không gọi quét biểu mẫu.
- Đo trên tài liệu nguồn thực tế có 25 trường bằng CPython 3.15.2 trên Windows 11. Hàng đọc trước nâng cấp dùng đường kiểm tra placeholder cũ. Chỉ số là thời gian thực của mỗi thao tác, không gồm 500 ms chờ Word lưu.

| Thao tác | Trung vị | P95 | Lượt |
| --- | ---: | ---: | ---: |
| Đọc DOCX bằng đường cũ | 4,38 ms | 9,28 ms | 70 |
| Đọc DOCX bằng Registry | 4,75 ms | 6,21 ms | 70 |
| Xem trước khi DOCX chưa đổi | 0,19 ms | 0,32 ms | 220 |
| 1.000 lượt tra cứu tên chuẩn trong bộ nhớ | 0,13 ms | 0,16 ms | 220 |

## Các tệp triển khai

| Phần triển khai | Thư mục | Tệp |
| --- | --- | --- |
| Danh mục, đồng bộ và lưu trữ | `src/services` | `field_catalog_service.py`, `field_registry.py`, `storage_service.py`, `backup_service.py`, `template_service.py` |
| Phân giải, kiểm tra và xuất | `src/services` | `placeholder_service.py`, `template_validation_service.py`, `validation_session.py`, `multi_record_service.py`, `profile_identity.py`, `export_service.py`, `template_studio_service.py`, `import_service.py`, `xlsx_service.py`, `record_export_service.py` |
| Giao diện | `src/ui_pyside` | `field_registry.py`, `window.py`, `field_preferences.py`, `template_studio.py`, `templates.py`, `multi_record.py`, `cases.py`, `export_dialog.py`, `import_dialog.py`, `xlsx_dialog.py` |
| Chẩn đoán | `src` | `diagnostics.py` |
| Đóng gói và smoke test | `scripts` | `build_release.py`, `package_release.py`, `verify_release.py`, `check_portable.py`, `smoke_pyside.py` |
| Unit test và integration test | `tests` | `test_field_catalog.py`, `test_field_registry.py` |
| Hướng dẫn áp dụng | Thư mục gốc và `docs` | `README.md`, `RELEASE_GUIDE.md`, `FIELD_REGISTRY.md` |
