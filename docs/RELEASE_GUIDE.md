# Word Support Portable

Word Support lưu hồ sơ trên máy, nhập Excel/CSV và tạo tài liệu Word từ biểu mẫu.

## Khởi chạy

1. Nếu nhận tệp `.sha256` từ cùng nguồn, dùng `Get-FileHash -Algorithm SHA256 -LiteralPath <tệp ZIP>` để đối chiếu mã băm.
2. Giải nén toàn bộ ZIP vào thư mục riêng có quyền đọc và ghi, ví dụ một thư mục trong Documents. Giữ `_internal` cạnh `Word_Support.exe`.
3. Mở `Word_Support.exe` hoặc tạo shortcut trỏ đến tệp này. Có thể chuyển cả thư mục sang ổ đĩa khác khi ứng dụng đã đóng.

Ứng dụng hướng tới Windows 10 (1809 trở lên) và Windows 11 x64. Gói chứa Python và thư viện chạy cục bộ. Xuất DOCX và làm việc với Excel/CSV hoạt động ngoại tuyến. Microsoft Word hoặc trình soạn thảo tương thích dùng để xem, sửa mẫu và tài liệu. Nhập mẫu DOC cũ cần Microsoft Word hoặc LibreOffice. Ứng dụng xuất DOCX và XLSX. Muốn tạo PDF, dùng chức năng lưu PDF trong trình soạn thảo.

EXE chưa ký số. SmartScreen có thể hiển thị cảnh báo. Kiểm tra nguồn nhận gói và SHA-256 trước khi mở.

## Biểu mẫu và hồ sơ

- Chọn **Biểu mẫu → Mở thư mục biểu mẫu** để mở kho `Templates`. Dán mẫu DOCX vào đây hoặc đặt trong các thư mục con nhiều cấp. Gói cài mới có `Templates/Các trường.docx` để khai báo trường. Kho chỉ có `Fields.docx` tiếp tục dùng tệp đó. Mở **Dữ liệu → Danh mục trường** khi cần đồng bộ thủ công hoặc xác nhận đổi tên.
- Đặt thẻ như `<<Họ và tên>>` trong một đoạn văn hoặc ô bảng. Chọn các mẫu cần dùng rồi điền trường hồ sơ. Có thể bấm đúp tên mẫu để mở bằng trình soạn thảo mặc định hoặc chọn **Mở để chỉnh sửa** để mở bằng Microsoft Word.
- Với tài liệu chưa có thẻ, chọn **Biểu mẫu → Thêm biểu mẫu… → Chuẩn hóa bằng Template Studio**. Dán danh sách trường theo từng dòng, chọn **Cập nhật danh sách**, xác nhận các vị trí rồi bấm **Lưu biểu mẫu**. Dùng **Ctrl+F** để tìm trong văn bản Word. Studio tạo bản sao để dùng với **Xuất Word**. DOCX và DOTX xử lý offline mà không cần Word. DOC, RTF và DOCM cần Microsoft Word hoặc LibreOffice cài trên máy. Với DOCM, xác nhận trước khi tạo bản DOCX không macro.
- Mở **Giao diện → Hiện chi tiết hồ sơ** để xem mã hồ sơ, tiến độ nhập, thứ tự trường và vụ tham gia. Trong phần này, dùng **Thứ tự trường** để chuyển cách sắp xếp.
- Khi danh sách gợi ý đang mở, nhấn **Tab** để điền mục đang chọn hoặc gợi ý đầu tiên. Khi danh sách đóng, **Tab** chuyển sang ô kế tiếp.
- Khi thêm tệp .doc từ menu **Biểu mẫu**, ứng dụng hiện tiến trình chuyển sang DOCX. Với lô nhiều tệp, nút **Dừng sau tệp hiện tại** cho phép hoàn tất tệp đang xử lý rồi dừng.
- Nếu đặt tệp `.doc` trực tiếp vào `Templates`, bấm **F5** để xem số mẫu Word 97–2003 chờ chuẩn hóa ở thanh trạng thái. Chọn **Biểu mẫu → Đồng bộ sang Docx** để tạo các bản DOCX còn thiếu bằng Microsoft Word hoặc LibreOffice. Các tệp DOC nguồn và bản DOCX cùng tên đã có được giữ lại.
- Rê chuột lên chấm màu để xem trạng thái. Nhấp chấm hoặc nhấn **Enter** khi đang trỏ tới mẫu để xem vị trí lỗi và đề xuất sửa. Lưu tệp trong Word rồi bấm **Kiểm tra lại**. Khi xuất lô có mẫu lỗi, dùng **Bỏ qua mẫu lỗi** để xuất các mẫu còn lại.
- Lưu thay đổi trong Word rồi nhấn **F5** để đọc lại danh sách. Dùng **Thêm biểu mẫu…**, **Đổi tên mẫu…**, **Chuyển nhóm…** hoặc **Xóa mẫu…** trong menu **Biểu mẫu**. Để phục hồi mẫu đã xóa, chép tệp từ `Backups/Deleted Templates` về `Templates` rồi nhấn F5. Khi đổi tên hoặc di chuyển bằng Explorer, sửa các bộ mẫu và cấu hình trường bắt buộc có tham chiếu cũ.
- Chọn **Hồ sơ → Lưu hồ sơ** hoặc nhấn `Ctrl+S`. Tick các mẫu rồi bấm **Xuất Word…**. Thư mục ban đầu là `Output`. Kết quả của mỗi mẫu xuất hiện trong cửa sổ kết quả lô.
- Màn hình kiểm tra trước khi xuất liệt kê trạng thái của cả lô. Chọn một vấn đề để sửa biểu mẫu, trường hồ sơ hoặc nguồn dữ liệu. Bấm **Xuất … mẫu đã đạt** để tiếp tục. Trường tùy chọn đang trống cần được xác nhận trước khi xuất.
- Với mẫu nhiều hồ sơ, dùng thẻ như `<<record1.Họ và tên>>` và `<<record2.Ngày sinh | longday>>`. Chọn hồ sơ cho từng vai trò trước khi xuất. Trong Studio, thao tác chọn tất cả kết quả cho một record dùng các tiêu đề nhóm đã nhận diện như **Người thứ nhất** và **Người thứ hai**.
- Để tiếp tục công việc ở buổi khác, chọn **Hồ sơ → Phiên soạn hồ sơ → Lưu phiên…**, rồi chọn **Mở phiên đã lưu…** khi quay lại. Mỗi kho giữ một phiên, gồm thứ tự mẫu, hồ sơ chứa thông tin chung và nguồn theo từng vai trò.
- Để đối chiếu bản mẫu của một tài liệu đã xuất, xem mã SHA-256 trong chi tiết kết quả. Chọn **Khôi phục phiên bản** trong Template Studio để xem mã và trường bắt buộc của bản mẫu đã lưu trước khi xác nhận.
- Bấm **Nhập Excel/CSV…** để xem trước và xác nhận nhập. Dùng **Hồ sơ → Xuất cập nhật Excel…** để tự ghép cột, tìm dòng hoặc thêm dòng trong tệp XLSX cho hồ sơ đang mở. Sau khi xem trước, bấm **Cập nhật tệp gốc** để ghi ngay hoặc **Xuất bản sao…** để lưu thành tệp riêng.
- Trong bản xem trước nhập Excel/CSV, chọn cột đã ghép tại **Đối chiếu theo** để tìm hồ sơ bằng mã. Xem dòng nào sẽ cập nhật hoặc thêm mới. Dùng **Chọn hồ sơ khớp…** khi một mã xuất hiện ở nhiều hồ sơ. Lưu mã có số 0 đầu dưới dạng văn bản để nhập chính xác.
- Dùng **Hồ sơ → Xuất toàn bộ hồ sơ ra Excel…** để lưu toàn bộ kho đã ghi, kể cả hồ sơ đang ẩn bởi tìm kiếm. Mở **Biểu mẫu → Cú pháp và định dạng placeholder…** để xem tên formatter và ví dụ ngay trong ứng dụng.

## Sao lưu, nâng cấp và quay lui

1. Lưu hồ sơ đang sửa rồi chọn **Dữ liệu → Tạo bản sao lưu…**. Tệp `.wsbackup` gồm dữ liệu JSON, Field Registry đã đồng bộ, kho cấu hình Form Designer và các tệp Word trong cây `Templates`. Để giữ mọi tệp và thư mục, đóng ứng dụng và sao chép cả thư mục cũ sang nơi lưu trữ riêng.
2. Ưu tiên giải nén gói `Application_Update.zip` vào một thư mục riêng, rồi chạy EXE mới với `--workspace` trỏ vào kho đã dùng. Để tạo một bản Portable độc lập, giải nén ZIP Portable ở nơi khác và dùng một bản sao toàn bộ thư mục `Templates` của kho cũ thay cho thư mục mẫu khởi tạo. Bước này giữ cả danh mục đã chỉnh có tên `Fields.docx` hoặc `Các trường.docx`. Chép `data.json`, `config`, `Output`, `Backups`, `Logs` và `settings.ini` từ kho cũ nếu có. Nếu kho cũ chỉ có `du_lieu.json`, di chuyển `data.json` rỗng của bản mới ra ngoài và đặt bản sao của `du_lieu.json` cạnh EXE. Giữ thư mục cũ để quay lui.
3. Mở bản mới, chạy **Biểu mẫu → Kiểm tra toàn bộ biểu mẫu…** và xuất thử. Nếu mẫu còn thẻ ngoặc nhọn, mở tài liệu trong Word và sửa sang cú pháp `<<Tên trường>>` tại các vị trí báo lỗi. Kiểm tra lại đường dẫn tuyệt đối của Excel liên kết hoặc thư mục xuất khi chuyển máy.
4. Khi cần quay lui, đóng bản mới và mở lại EXE cũ bằng bản sao kho trước nâng cấp. Nếu nâng cấp tại chỗ, dùng các DOCX gốc trong `Backups/Placeholder-…` hoặc `.wsbackup` trước chuyển đổi. Lưu riêng bản sao mọi hồ sơ và tài liệu tạo sau nâng cấp trước khi khôi phục.

Có thể khôi phục `.wsbackup` vào thư mục mới bằng **Dữ liệu → Khôi phục từ bản sao…**. Để mở thư mục đã phục hồi, dùng lệnh dưới đây với đường dẫn thực tế.

```powershell
.\Word_Support.exe --workspace 'D:\Hồ sơ đã khôi phục'
```

Đặt thiết lập Portable `settings.ini` trong cùng kho làm việc. Bản chạy từ mã nguồn cũ lưu thiết lập giao diện trong tài khoản Windows.

Gói `Application_Update.zip` chứa thành phần ứng dụng và tài liệu. Giải nén vào thư mục riêng rồi chạy EXE mới với `--workspace` trỏ vào thư mục chứa kho hiện tại, kể cả khi kho nằm cạnh EXE cũ. Sao lưu kho trước khi chuyển phiên bản. Đóng bản cũ trước khi mở bản mới trên cùng kho.

Với bản chạy từ mã nguồn, dùng `--workspace` trỏ tới một thư mục ngoài kho Git để lưu hồ sơ vận hành. Khi cần giữ lịch sử phiên bản Template Studio, sao chép cả thư mục `Backups` cùng kho làm việc.

## Xử lý lỗi

- Khi kho mẫu trống hoặc chưa có, ứng dụng tạo lại thư mục nếu cần. Thêm DOCX rồi nhấn F5. Các tệp tạm có tên bắt đầu bằng `~$` được bỏ qua.
- Khi mẫu bị khóa hoặc lỗi, đóng Word, kiểm tra tệp bằng trình soạn thảo, rồi làm mới hoặc thử xuất lại.
- Nếu dữ liệu lỗi, giữ bản JSON để đối chiếu và khôi phục từ bản sao. Nếu bị từ chối ghi, đóng ứng dụng đang dùng cùng kho và kiểm tra quyền trên thư mục. Chép toàn bộ ứng dụng vào thư mục người dùng nếu nơi hiện tại chỉ cho đọc.
- Nếu bố cục không tải được, mở **Hồ sơ → Cấu hình trường nhập… → Quản lý → Khôi phục kho cấu hình trước…** để dùng bản sao gần nhất. Ứng dụng dùng bố cục nhập mặc định trong lúc kho cấu hình bị lỗi.
- Để ghi chẩn đoán, chạy `.\Word_Support.exe --verbose` và xem `Logs/Word_Support.log`. Để kiểm tra Qt, hồ sơ tổng hợp, DOCX và XLSX tại chỗ, chạy `.\Word_Support.exe --diagnostics 'D:\word-support-check.json'` với tên tệp chưa tồn tại.
