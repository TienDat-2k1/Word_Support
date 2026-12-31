# Ghi chú phát hành Word Support

## 2.0.2

- Thêm formatter `given_name` để lấy từ cuối của họ tên. Ví dụ `Nguyễn Văn An` hiển thị thành `An`.

## 2.0.1

- Bỏ công cụ chuyển đổi cú pháp placeholder. Kiểm tra biểu mẫu tiếp tục báo vị trí thẻ cũ để người dùng sửa.
- Gộp các mục mở Form Designer trên thanh menu vào **Hồ sơ → Cấu hình trường nhập…**.

## 2.0.0

- Dùng `<<Tên trường | formatter>>` trong Field Registry, Template Studio, kiểm tra biểu mẫu và xuất Word. Thẻ ngoặc nhọn trong mẫu được báo tại vị trí cần chuyển đổi.
- Chọn **Biểu mẫu → Chuyển đổi cú pháp placeholder…** để xem trước, sao lưu và chuyển các thẻ hợp lệ trong DOCX. Bản cập nhật ứng dụng dùng chung đường dẫn kho hiện có qua `--workspace`.
- Giữ mã trường, alias, cấu hình Form Designer và kết quả formatter khi chuyển đổi. Gói cài mới có danh mục trường dạng DOCX ở ngoài EXE.

## 1.9.2

- Dùng `Templates/Các trường.docx` làm danh mục chuẩn. Kho chỉ có `Fields.docx` vẫn đồng bộ được. Đồng bộ bỏ qua các dòng trống trong bảng khai báo và giữ bản đang dùng khi tệp nguồn tạm thời bị lỗi.
- Tái sử dụng kết quả xem trước danh mục khi nguồn và cấu hình giữ nguyên. Giảm thao tác phân giải đường dẫn khi kiểm tra lô Word và giữ cùng thời điểm hệ thống cho các mẫu dùng nhiều nguồn hồ sơ.
- Bản Portable mới dùng danh mục mặc định gồm 25 khai báo trường. Gói cập nhật ứng dụng dùng trực tiếp với kho cũ qua `--workspace`.

## 1.9.1

- Tích hợp Field Registry và Form Designer vào kho Portable. Mở **Hồ sơ → Cấu hình trường nhập…** để thiết kế và áp dụng bố cục.
- Cho phép sửa ô chỉ đọc khi giá trị thiếu hoặc sai theo quy tắc đang áp dụng. Làm mới các mẫu liên quan khi sửa một trường qua alias trong bước kiểm tra trước khi xuất.
- Kiểm tra cấu trúc kho bố cục và Field Registry trước khi tải. Khôi phục bố cục đã lưu từ bản sao gần nhất, với chế độ nhập mặc định khi tệp chính lỗi.
- Chỉ tổng hợp quy tắc Form Designer có hiệu lực trong luồng nhập liệu và kiểm tra trước khi xuất. Kiểm thử mở lại hồ sơ, cấu hình và cập nhật ứng dụng bằng EXE Portable.

## 1.9.0

- Chọn cột định danh đã ghép trong bản xem trước nhập Excel/CSV. Hiển thị dòng thêm mới, cập nhật và dòng cần xử lý.
- Khi nhiều hồ sơ khớp mã, chọn rõ hồ sơ đích. Kiểm tra mã trống, mã trùng trong các dòng đã chọn và số Excel có thể mất số 0 đầu trước khi ghi.

## 1.8.0

- Kiểm tra cả lô trước khi xuất Word, hiển thị theo mẫu các lỗi thẻ, lỗi nguồn hồ sơ và trường cần sửa.
- Sửa trực tiếp từ dòng vấn đề và kiểm tra lại các mẫu liên quan. Chọn xuất các mẫu đã đạt, xác nhận riêng nếu chấp nhận trường tùy chọn còn trống.

## 1.7.0

- Lưu và mở lại một phiên soạn hồ sơ trong mỗi kho, gồm thứ tự biểu mẫu, hồ sơ chứa thông tin chung và hồ sơ theo từng vai trò.
- Báo tệp mẫu không đọc được, mẫu đã thay đổi và hồ sơ cần chọn lại. Kiểm tra phiên bản mẫu trước khi ghi tài liệu Word.
- Hiện mã SHA-256 của mẫu trong chi tiết kết quả xuất. Template Studio hiển thị cùng mã, các trường bắt buộc và lỗi thẻ khi xem trước một bản sao để khôi phục.

## 1.6.2

- Ánh xạ trường thông tin chung và nhiều hồ sơ trong các đoạn Word có dấu ngắt dòng. Giữ dấu ngắt, định dạng và cấu trúc Word khi thay placeholder.
- Giới hạn thao tác chọn tất cả theo nhóm record đã nhận diện, giữ đúng namespace khi đổi nguồn, hoàn tác và làm lại.
- Sửa xuất thử trước khi lưu trong Create Mode và số trường thiếu của hồ sơ có giá trị mặc định.
- Tăng tốc kiểm tra xung đột khi ánh xạ nhiều vị trí và kiểm tra biểu thức lặp khi xuất Word.
- Kiểm tra xuyên suốt Create Mode, Edit Mode, lựa chọn hồ sơ và xuất Word trong bản Windows Portable.

## 1.6.1

- Nhấn Tab để điền mục đang chọn trong danh sách gợi ý của trường hồ sơ. Nếu chưa chọn mục nào, dùng gợi ý đầu tiên.
- Hiển thị tiến trình chuyển DOC sang DOCX trong ứng dụng. PowerShell và LibreOffice chạy nền trên Windows.

## 1.6.0

- Thêm hai cách sắp xếp trường hồ sơ. Mặc định theo bố cục nghiệp vụ, có thể chuyển sang thứ tự xuất hiện trong biểu mẫu.
- Bố trí trường ngắn theo hai cột khi đủ chỗ và dùng ô nhiều dòng cho địa chỉ, nội dung, lời khai và ghi chú.
- Mở chi tiết kiểm tra bằng một lần nhấp vào chấm màu hoặc phím Enter. Dành phần còn lại của mỗi dòng cho tên mẫu.
- Thay biểu tượng ứng dụng và biểu tượng EXE bằng thiết kế tài liệu có dấu kiểm.

## 1.5.0

- Nâng cấp giao diện ba vùng theo phong cách Modern Office, với giao diện sáng và tối, trạng thái lưu và tiến độ của các trường bắt buộc.
- Đồng bộ cây biểu mẫu với danh sách đã chọn, hỗ trợ bỏ chọn bằng chuột hoặc phím Delete và tìm trường khi cấu hình Validation.
- Giữ vị trí danh sách khi nội dung hồ sơ thay đổi và trả lại chiều cao thanh tiến độ cho hộp thoại tác vụ.
- Phát hành Windows Portable với biểu tượng ứng dụng, phiên bản hiển thị trong thanh trạng thái và kho Templates có thể chỉnh sửa cạnh EXE.

## 1.4.0

- Xuất toàn bộ hồ sơ đã lưu ra XLSX, giữ trường riêng, số 0 đầu, dữ liệu nhiều dòng và mã hồ sơ nếu kho có lưu.
- Tính ngày theo ngày, tuần, tháng và năm. Thêm `longday`, hỗ trợ ngày thiếu tháng hoặc ngày, cùng định dạng văn bản và chuỗi formatter.
- Dùng chung cách đọc thẻ cho kiểm tra mẫu, nhận diện trường, xem trước và ghi Word. Mỗi lô xuất dùng cùng ngày cục bộ.
- Kiểm tra Word và xuất toàn bộ Excel từ bản Windows Portable, sử dụng các phụ thuộc cục bộ.

## Chưa phát hành

- Hiển thị cây biểu mẫu nhiều cấp, đồng bộ dấu chọn trong thư mục và lưu đường dẫn phân biệt các mẫu trùng tên.
- Báo từng lỗi thẻ Word theo vị trí, hỗ trợ mở mẫu để sửa, kiểm tra lại và bỏ qua mẫu lỗi trước khi xuất.
- Hiển thị trạng thái kiểm tra bằng chấm màu, kèm chi tiết khi rê chuột.

- Thêm bản Windows Portable x64 với EXE PyInstaller và thư mục biểu mẫu, dữ liệu, đầu ra và cấu hình cạnh ứng dụng.
- Thêm thao tác đổi tên mẫu, giữ các tham chiếu khi đổi tên hoặc chuyển nhóm và lưu mẫu đã xóa trong `Backups/Deleted Templates`.
- Thêm quy trình build Portable, kiểm thử EXE từ ZIP và hướng dẫn nâng cấp giữ hồ sơ, mẫu và tệp đã xuất.

- Dùng phông chữ hệ thống và tăng độ tương phản cho chữ, gợi ý nhập, thông báo lỗi và mục đang chọn trong giao diện sáng và tối.
- Thêm bộ lọc hồ sơ theo liên kết Excel, sắp xếp theo tên và lọc biểu mẫu theo trạng thái. Làm rõ nút xuất Word, nhãn nhập và hướng dẫn định dạng ngày.
- Tăng tốc khởi động, tìm hồ sơ và kiểm tra mẫu trước khi xuất. Dùng JSON gọn hơn và tiếp tục đọc được các tệp dữ liệu đã lưu.
- Thêm tiến trình và khả năng dừng khi thêm nhiều mẫu. Cho phép hủy sao lưu, khôi phục và chuẩn bị tệp Excel trước bước ghi kết quả.
- Chuẩn hóa thông báo lỗi tệp bằng tiếng Việt và thêm chẩn đoán qua `--verbose` với số lượng xử lý và loại lỗi.

## 1.3.3

- Hiển thị số lượng và danh sách biểu mẫu đã tick bên dưới cây biểu mẫu, theo thứ tự xuất Word.

## 1.3.2

- Mở ứng dụng với toàn bộ biểu mẫu ở trạng thái bỏ tick. Có thể chọn lại các bộ mẫu đã lưu.
- Nút **Bỏ chọn** xóa dấu tick của tất cả biểu mẫu, kể cả khi đang tìm kiếm hoặc lọc.

## 1.3.1

- Trong cửa sổ xem trước Excel, nút **Cập nhật tệp gốc** ghi trực tiếp vào tệp đã chọn. Dùng **Xuất bản sao…** nếu cần lưu thành tệp riêng.
- Tệp khóa cập nhật Excel trên Windows tự dọn khi đóng tác vụ.

## 1.3.0

- Khai báo trường bắt buộc theo từng mẫu Word và hiển thị số trường còn cần sửa.
- Xem các trường cần hoàn tất theo mẫu và nhảy trực tiếp tới ô nhập.
- Kiểm tra cấu hình trường bắt buộc trước khi xuất và kiểm tra lại khi ghi từng tài liệu. Bản sao lưu chứa cấu hình của các mẫu.

## 1.2.0

- Lưu bộ biểu mẫu theo từng công việc với thứ tự xuất riêng.
- Chọn, sửa tên, đổi thứ tự hoặc xóa bộ ngay từ ngăn biểu mẫu. Kho hồ sơ ghi nhớ bộ đang dùng và lưu cùng bản sao lưu.
- Cảnh báo khi bộ thiếu tệp và giữ khả năng chọn mẫu thủ công.

## 1.1.4

- Viết lại README theo trình tự cài đặt, thêm mẫu, quản lý hồ sơ, xuất Word, nhập Excel/CSV và sao lưu.
- Dùng `main.py` và `requirements.txt` cho cả cài mới lẫn mở dữ liệu từ bản thử. Chọn thư mục dữ liệu bằng `--workspace`.
- Dọn bộ nhớ đệm Python, tệp khóa Word cũ và gói ZIP thử trước khi có phiên bản.

## 1.1.3

- Bấm đúp vào ô tick trong danh sách biểu mẫu không còn mở tệp Word. Bấm đúp vào tên tệp vẫn mở mẫu.

## 1.1.2

- Mở trực tiếp tài liệu Word đã tạo từ bảng kết quả xuất.
- Xóa mẫu ngay dưới danh sách biểu mẫu, với xác nhận trước khi xóa.
- Chọn giao diện sáng, tối hoặc theo hệ thống. Lựa chọn được lưu theo tài khoản Windows.

## 1.1.1

- Hiển thị đầy đủ tên tệp biểu mẫu kèm đuôi .docx. Tên dài tự xuống dòng theo chiều rộng của ngăn danh sách.

## 1.1.0

- Chuyển điểm khởi chạy `main.py` và toàn bộ giao diện Windows sang PySide6 Qt Widgets.
- Hỗ trợ quản lý hồ sơ, xem trước và nhập Excel/CSV, quản lý nhóm biểu mẫu, xuất Word theo lô và sao lưu–khôi phục từ giao diện Qt.
- Giữ định dạng lưu trữ và đường dẫn dữ liệu đang dùng. Dùng `--workspace` để chọn thư mục dữ liệu hoặc `main_pyside.py` để mở thư mục mặc định của bản thử.
- Gói Windows kiểm tra cài đặt sạch và các luồng Qt ở mức thu phóng mô phỏng 100%, 125% và 150%.

## 1.0.0

- Đọc được hồ sơ từ `du_lieu.json` khi thiếu `data.json`. Lần lưu đầu tiên tạo tệp chính và giữ nguồn cũ để đối chiếu.
- Bản cài mới trên Windows lưu dữ liệu trong thư mục theo tài khoản. Bản cài cũ giữ đường dẫn tương thích và có thể chọn thư mục qua `WORD_SUPPORT_HOME`.
- Menu **Dữ liệu** hỗ trợ tạo bản sao có SHA-256, xem trước và khôi phục vào một thư mục riêng.
- Gói Windows dùng Python 3.15 x64 có Tcl/Tk. Phụ thuộc trực tiếp và gián tiếp được cố định theo bộ đã kiểm thử.

### Nâng cấp

Tạo bản sao hồ sơ và thư mục mẫu trước khi chuyển phiên bản. Giải nén gói vào thư mục ứng dụng mới và dùng `WORD_SUPPORT_HOME` để chọn thư mục dữ liệu hiện hành hoặc bản phục hồi đã xác minh.

### Quay lui

Giữ gói và mã SHA-256 của bản trước. Khi cần quay lui, dừng ghi, tạo bản sao riêng của dữ liệu hiện tại và đối chiếu dữ liệu phát sinh. Khởi chạy bản trước bằng một thư mục phục hồi riêng đã thử mở thành công. Xem hướng dẫn trong README để kiểm tra hồ sơ, lựa chọn và mẫu trước khi dùng lại.
