# Nghiệm thu Template Studio và chỉnh sửa biểu mẫu

## Quy trình sử dụng

**Import Mode.** Chọn **Thêm biểu mẫu → Chuẩn hóa bằng Template Studio**. Mở tệp Word, nhập mỗi trường trên một dòng hoặc chọn từ danh mục. Dùng tiêu đề `[record1]`, `[record2]` để nhóm trường theo nguồn. Chọn **Cập nhật danh sách**, chọn trường và xem vị trí được đề xuất. Với vùng chưa rõ, bôi đen đúng chỗ trên bản xem trước, chọn **Dùng vùng chọn** và **Xác nhận ánh xạ**. Mục **Tùy chọn ánh xạ** có lệnh xác nhận các vị trí rõ ràng, cấu hình kiểm tra dữ liệu và sao chép placeholder. Dùng **Kiểm tra biểu mẫu** rồi **Lưu biểu mẫu** để chọn tên và thư mục trong thư viện.

**Edit Mode.** Nhấp dấu trạng thái của biểu mẫu trong cây rồi chọn **Chỉnh sửa biểu mẫu** trong **Chi tiết kiểm tra biểu mẫu**. Bạn có thể chọn một lỗi trước khi mở để Studio tìm vị trí tương ứng. Studio tải DOCX và cấu hình theo đường dẫn tương đối của biểu mẫu. Chọn **Thông tin…** để chỉnh tên hiển thị, mã, danh mục và mô tả. Danh mục là thông tin phân loại có thể tìm kiếm. Để chuyển tệp sang thư mục khác, dùng lệnh **Chuyển nhóm** của thư viện.

Chọn một lần xuất hiện của placeholder để thay đổi trường, nguồn, formatter hoặc tham số, rồi chọn **Xác nhận ánh xạ**. Trong **Tùy chọn ánh xạ**, bạn có thể đặt tên hiển thị, chỉnh giá trị mặc định và cấu hình điều kiện kiểm tra dữ liệu hoặc trạng thái bắt buộc. Giá trị mặc định dùng formatter `default(...)` của bộ xuất Word. **Xóa placeholder** áp dụng cho lần xuất hiện đang chọn. Để thêm placeholder, nhập hoặc chọn trường, bấm **Nhận diện lại**, chọn vị trí trong tài liệu và xác nhận ánh xạ.

Chuyển giữa **Bản gốc** và **Sau chuẩn hóa** để đối chiếu. Xanh lá biểu thị placeholder hợp lệ hoặc thay đổi đã xác nhận, xanh dương biểu thị vùng đang chọn hoặc vị trí rõ ràng, cam biểu thị đề xuất cần xem lại, đỏ biểu thị lỗi. Đây là văn bản trích xuất. Màu đánh dấu chỉ dùng trong giao diện.

Trong **Tài liệu**, dùng **Thay tài liệu nguồn…** để nạp một tệp vào bản nháp. Nếu sửa bằng Word, chọn **Mở bản làm việc bằng Word**, lưu và đóng tệp trong Word, rồi chọn **Nạp bản làm việc đã sửa**. Studio đối chiếu trường mới, trường biến mất và những placeholder có thay đổi về cú pháp hoặc số lần xuất hiện. Các ánh xạ nháp ở đoạn khớp chính xác được giữ lại. Thay đổi ở đoạn cần xác nhận lại xuất hiện trong báo cáo đối chiếu.

Dùng **Xuất thử…** để nhập dữ liệu mẫu cho từng nguồn hồ sơ và tạo DOCX ở ngoài thư viện. **Lưu thay đổi…** hiển thị danh sách thay đổi và yêu cầu xác nhận. Mỗi lần cập nhật tạo một ZIP chứa DOCX và cấu hình tại `Backups/Template Studio/<ID biểu mẫu>/`. Chọn **Tiếp tục sau khi lưu** để tiếp tục trên phiên bản vừa ghi. **Lưu bản mới…** tạo một DOCX độc lập với cấu hình đi kèm. **Hủy** có thể bỏ toàn bộ bản nháp. Nếu tệp trên đĩa đã thay đổi, dùng **Đọc lại tệp** hoặc xác nhận lưu bản sao từ phiên đang xem.

Chọn **Khôi phục phiên bản…** để đưa cả DOCX và cấu hình về một phiên bản đã sao lưu. Thao tác cũng sao lưu phiên bản trước khi khôi phục. Các bản DOCX rời do phiên bản Studio cũ tạo cần được chọn qua **Thay tài liệu nguồn…**, vì chúng chỉ chứa tài liệu Word.

Khi đổi tên hoặc xóa trường còn được tham chiếu bởi cấu hình, Studio liệt kê các trường cần xử lý. Mở **Trường bắt buộc và kiểm tra dữ liệu** để xử lý các quy tắc tương ứng trước khi lưu. Dữ liệu hiện có của hồ sơ vẫn lưu dưới tên trường cũ. Lỗi dữ liệu và lỗi cú pháp được hiển thị riêng trong Chi tiết kiểm tra.

## Ảnh giao diện

- [Import Mode](Template-Studio-Import.png)
- [Edit Mode, chọn lỗi và xem đề xuất formatter](Template-Studio-Edit.png)
- [Chi tiết kiểm tra biểu mẫu](Chi-tiet-kiem-tra.png)

## Rà soát kiến trúc và lỗi được xử lý

| Thành phần | Kết quả |
| --- | --- |
| Đọc Word, bộ chuyển đổi và quản lý tệp | Dùng lại bước phân loại nội dung DOC/DOCX/DOTX/RTF/DOCM, thư mục tạm của bộ chuyển đổi và bản chụp tài liệu. Đọc lại DOCX có nội dung và phiên bản giống nhau tái sử dụng kết quả phân tích. |
| Phân tích danh sách, dò nhãn và vị trí | Giữ bộ phân tích gạch đầu dòng và nhóm record hiện có. Xác nhận hàng loạt chỉ nhận ứng viên rõ ràng, duy nhất và không trùng vị trí với ứng viên của trường khác. Các trường hợp còn mơ hồ cần xác nhận từng vị trí. |
| Bộ phân tích cú pháp và Formatter Registry | Cả hai chế độ dùng chung trình phân tích biểu thức khi xuất Word. Có thể sửa formatter, giữ tham số khi chuẩn hóa bí danh và đề xuất `longday` cho `longdays`. Ánh xạ sửa cũ gắn với từng vùng ký tự, kể cả khi thẻ giống nhau xuất hiện nhiều lần. |
| Template Writer | Có thể thay hoặc xóa đúng chuỗi đã nhận diện, kể cả qua nhiều run. Ghi OOXML vào bản sao và kiểm tra số lượng thẻ mà bộ xuất Word đọc được. Các phần ZIP không liên quan được giữ nguyên. |
| Template Validator | Kết quả có loại lỗi và khoảng ký tự khi khớp chính xác. Chi tiết kiểm tra cho phép chọn lỗi, xem cú pháp và đề xuất. Nếu phạm vi chưa xác định, Studio hiện lỗi để tìm thủ công. |
| Lưu và đồng bộ | Ghi tệp trung gian cùng ổ đĩa, kiểm tra nguồn trước khi công bố và giữ bản sao lưu. Khôi phục DOCX nếu lưu cấu hình thất bại và tệp đích còn khớp bản vừa ghi. Sau khi lưu, chỉ đọc lại mẫu đã sửa hoặc mới tạo. |
| Worker và cache | Dùng tiến độ và executor hiện có. Đổi formatter cập nhật biểu thức tại chỗ. Xác nhận, hoàn tác và làm lại cập nhật những đoạn xem trước bị ảnh hưởng. Bản DOCX đã kiểm tra được tái sử dụng khi lưu cùng tập chỉnh sửa. Studio được tải khi người dùng mở. |
| Xuất Word và Multi-Record Merge | Dùng trình xuất, thứ tự nguồn và Formatter Registry hiện có. Kiểm thử định dạng ngày và hồ sơ khác nhau theo record. |

Các tệp mã thay đổi trong đợt này gồm `src/services/placeholder_service.py`, `src/services/template_validation_service.py`, `src/services/template_studio_document.py`, `src/services/template_studio_service.py`, `src/ui_pyside/template_studio.py`, `src/ui_pyside/templates.py`, `src/ui_pyside/window.py`, `tests/test_template_studio.py` và `scripts/smoke_pyside.py`. Bản sao ở `Backups/TemplateStudio-before-edit-mode.zip` chứa tệp đang sửa trước triển khai theo đúng đường dẫn, kèm mốc Git `6c9c316a92c78365bd185504538fad89bc03b4ed`.

## Kiểm thử định dạng, lưu và hồi quy

- Dùng DOCX và hồ sơ tổng hợp. Kiểm tra nhãn có dấu chấm, gạch dưới, khoảng trắng, nhiều nhãn cùng dòng, ngày chia phần, tab leader, ô gộp, chữ nhúng trong nhiều run, placeholder cũ, biểu mẫu trống và nhiều record.
- Mở lại DOCX sau khi sửa và kiểm tra CRC. Đối chiếu byte của mọi thành phần ZIP ngoài XML đã sửa. Các ca Word còn kiểm tra màu và kiểu run, tab stop, bảng gộp, section, bookmark, hyperlink, hình ảnh, đầu/chân trang và xuất Word.
- Kiểm tra sửa một trong hai placeholder trên cùng đoạn, lỗi thiếu dấu đóng, formatter sai, xóa placeholder, hoàn tác và làm lại. Kiểm tra hai mẫu trùng tên khác thư mục, tải cấu hình bắt buộc từ đúng ID và giữ bản nháp, checkbox, nhóm thu gọn sau khi lưu.
- Kiểm tra DOCX nguồn bị sửa bên ngoài, lưu thành bản mới, tệp bị khóa thật bằng chia sẻ tệp Windows, lỗi ghi cấu hình, khôi phục, trùng tên và hủy tác vụ. Đối chiếu mẫu nguồn, mẫu trùng tên và bản sao lưu sau các phép thử.
- Kiểm thử Qt riêng xác nhận formatter đang chỉnh sửa bật trạng thái **Chưa lưu**, **Tiếp tục chỉnh sửa** giữ cửa sổ mở, **Bỏ thay đổi** giữ bản DOCX vừa lưu và **Tiếp tục sau khi lưu** tải lại đúng phiên bản. `data.json` và DOCX đang có thay đổi từ trước trong thư viện giống từng byte với checkpoint.
- Bộ kiểm thử tăng từ **120 lên 123 ca**, đều qua. Smoke Qt ở DPI 100%, 125%, 150% và 200% qua các luồng hồ sơ, CSV/Excel, mẫu đa cấp, bộ mẫu, trường bắt buộc, sao lưu, khôi phục và xuất Word.
- Kết quả COM trong phiên chạy là `0x80070520`. Các ca phân loại định dạng và chuyển đổi mô phỏng chạy trong bộ kiểm thử. Đổi tệp DOC thật bằng Microsoft Word và đối chiếu dàn trang trực quan vẫn cần phiên desktop có quyền mở Word.

## So sánh hiệu năng

Windows 11 x64, CPython 3.15.2, một DOCX tổng hợp 2.000 đoạn. Đo 15 lượt cho mỗi thao tác bằng `perf_counter` trên mã chụp trước thay đổi và mã hiện tại. Số đo tính bằng ms.

| Thao tác | Trước, trung vị | Sau, trung vị | Trước, p95 | Sau, p95 |
| --- | ---: | ---: | ---: | ---: |
| Đọc và phân tích DOCX | 64,7 | 63,9 | 80,5 | 80,3 |
| Đọc lại DOCX không đổi | 65,7 | 31,8 | 81,3 | 33,3 |
| Kiểm tra rồi lưu bản sao có một chỉnh sửa | 308,3 | 50,3 | 378,0 | 63,6 |

Phép đo cuối đi qua writer và validator. Các số trên là thời gian quan sát được trên máy nghiệm thu và có thể thay đổi theo tải hệ thống.

## Đóng gói Windows x64

Đã đóng gói bản QA Portable **1.6.1** từ kho phụ thuộc cục bộ. ZIP có kích thước 33,2 MiB. Công cụ nghiệm thu đã giải nén, kiểm tra gói, chạy EXE và mở bằng shortcut. Kiểm thử trên bản nhị phân qua. Thời gian xuất hiện cửa sổ trung vị qua ba lượt là 0,511 giây.

- [Gói QA Portable](../../dist/QA-Portable-1.6.1-20261221T164324Z-vv4r18h9/Word_Support_v1.6.1_Windows_x64_Portable.zip)
- [Kết quả kiểm thử bản nhị phân](../../dist/QA-Portable-1.6.1-20261221T164324Z-vv4r18h9/RUNTIME_TESTS.json)
- SHA-256 của ZIP là `ED0C59AE075528D08F142B38456E69381AC382C668F7618E62A765B2FA604B8B`.

Bản đóng gói sẵn sàng cho QA nội bộ. Nghiệm thu phát hành còn bước chuyển DOC thật và đối chiếu dàn trang trong phiên Microsoft Word tương tác.

## Giới hạn

Vùng xem trước hiển thị chữ trích xuất. Số trang, cách xuống dòng và dàn trang cuối phụ thuộc độ dài chữ và Microsoft Word. Text Box, Shape, field code và các cấu trúc Word đặc biệt có cảnh báo khi phát hiện và cần thao tác trong Word. Trường hợp không xác định được phạm vi ký tự dùng tìm kiếm thủ công. Việc kiểm tra tệp nguồn ngay trước khi thay thế và thao tác thay thế nguyên tử trên hệ thống tệp là hai thao tác riêng. Một chương trình khác thay đúng lúc giữa hai thao tác vẫn có thể tạo xung đột.
