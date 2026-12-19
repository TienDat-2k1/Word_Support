# Word Support

Word Support là ứng dụng Windows để quản lý hồ sơ, nhập dữ liệu từ Excel hoặc CSV và tạo tài liệu Word từ biểu mẫu. Hồ sơ được lưu cục bộ.

## 1. Cài đặt và mở ứng dụng

**Windows Portable x64.** Giải nén toàn bộ gói `Word_Support_vX.Y.Z_Windows_x64_Portable.zip` vào nơi có quyền ghi. Mở `Word_Support.exe` và giữ `_internal` cạnh EXE. Ứng dụng chạy ngoại tuyến và đã có Python trong gói. Xem [hướng dẫn Portable](docs/RELEASE_GUIDE.md).

**Chạy từ mã nguồn.** Cài CPython 3.15 x64 trên Windows. Mở PowerShell trong thư mục có `main.py` và chạy những lệnh sau.

```powershell
py -3.15 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --only-binary=:all: --no-deps -r requirements.txt
.\.venv\Scripts\python.exe -m pip check
.\.venv\Scripts\python.exe main.py
```

Từ lần sau, chạy lệnh cuối để mở ứng dụng. Bạn có thể tạo tệp `.docx` mà không cần cài Microsoft Word. Để xem hoặc sửa tài liệu, dùng ứng dụng đọc Word mặc định của Windows. Muốn thêm mẫu `.doc` cũ, máy cần LibreOffice hoặc Microsoft Word để chuyển đổi sang `.docx`. Hãy kiểm tra lại bố cục sau khi chuyển.

## 2. Thêm biểu mẫu Word

1. Chuẩn bị tệp Word với các thẻ đặt ở vị trí muốn điền, ví dụ `{{Họ và tên}}`, `{{Địa chỉ}}` và `{{Ngày sinh}}`. Đặt trọn mỗi thẻ trong cùng một đoạn văn hoặc ô bảng.
2. Chọn **Biểu mẫu → Thêm biểu mẫu…**, chọn tệp Word rồi chọn nhóm hoặc nhập đường dẫn như `Nghiệp vụ/Tiếp nhận`. Có thể để trống nhóm để lưu mẫu ở thư mục chính.
3. Tick các mẫu muốn dùng để hiện trường tương ứng trong **Thông tin hồ sơ**. Tick một thư mục để chọn toàn bộ mẫu bên trong. Dấu chọn một phần cho biết thư mục còn mẫu chưa được chọn.

Bấm đúp vào **tên tệp** để mở mẫu. Có thể thêm, sửa, đổi tên, di chuyển hoặc xóa DOCX trực tiếp trong cây thư mục `Templates`, rồi nhấn **F5** để cập nhật. Trên bản Portable, thư mục này nằm cạnh EXE. Tên giống nhau ở các thư mục khác nhau được phân biệt theo đường dẫn tương đối. Khi xác nhận **Xóa mẫu…**, ứng dụng chuyển mẫu vào `Backups/Deleted Templates` để có thể lấy lại.

Trong menu **Biểu mẫu**, chọn **Kiểm tra biểu mẫu đang chọn…** hoặc **Kiểm tra toàn bộ biểu mẫu…**. Lọc **Mẫu có lỗi cấu trúc** để tìm mẫu lỗi hoặc tệp không đọc được. Rê chuột lên chấm màu trong cột **Kiểm tra** để xem trạng thái và số lượng. Bấm đúp để xem thẻ, đoạn chứa lỗi, vị trí và đề xuất sửa. Từ hộp thoại, có thể sao chép báo cáo, mở thư mục chứa mẫu, mở tệp bằng Microsoft Word hoặc kiểm tra lại sau khi lưu.

Có thể dùng `{{Ngày sinh|ngày}}`, `{{Ngày sinh|tháng}}`, `{{Ngày sinh|năm}}` để tách phần ngày, hoặc `{{today|năm}}` để lấy năm hiện tại. Nhập ngày theo dạng `dd/mm/yyyy`. Thẻ có thể nằm trong thân tài liệu, bảng, đầu trang hoặc chân trang. Nếu thẻ nằm trong hộp chữ, chú thích hoặc vùng theo dõi thay đổi, hãy chuyển thẻ vào phần nội dung được hỗ trợ.

## 3. Tạo hồ sơ và xuất tài liệu

1. Bấm **Hồ sơ mới** hoặc `Ctrl+N`. Đặt tên hồ sơ, điền các trường rồi bấm **Lưu hồ sơ**. Dùng `Ctrl+O` để tìm hồ sơ cũ bằng tên có dấu hoặc không dấu.
2. Kiểm tra các mẫu đã tick và bấm **Xuất Word…**. Khi có lỗi mẫu, chọn **Bỏ qua mẫu lỗi** để xuất các mẫu còn lại hoặc **Quay lại chỉnh sửa**. Kiểm tra các trường còn trống, rồi chọn thư mục lưu.
3. **Kết quả xuất Word** hiển thị tên tệp đã tạo và các trường còn thiếu của từng mẫu. Chọn một dòng để xem đường dẫn đầy đủ và dùng **Mở tệp đã xuất** hoặc **Mở thư mục**.

Nếu một mẫu bị lỗi, sửa mẫu rồi chọn **Thử lại mẫu lỗi đã chọn** hoặc **Thử lại tất cả mẫu lỗi**. Nếu đã bấm **Dừng sau tệp hiện tại**, dùng **Tiếp tục mẫu chưa xuất** để hoàn thành phần còn lại. Các lượt này dùng dữ liệu hồ sơ và thư mục xuất của lô hiện tại. Muốn đổi dữ liệu, đóng bảng kết quả và bắt đầu lượt xuất mới.

### Trường cần hoàn tất

1. Bấm vào tên tệp trong ngăn **Biểu mẫu Word**, rồi chọn **Biểu mẫu → Trường bắt buộc của mẫu…**. Tick các trường phải nhập và bấm **Lưu cấu hình**. Mỗi mẫu có thiết lập riêng.
2. Khi sửa hồ sơ, cột **Kiểm tra** báo mẫu nào còn trường cần sửa. Bấm **Trường cần hoàn tất** ở phần **Thông tin hồ sơ** để xem danh sách theo các mẫu đang tick.
3. Chọn một trường rồi bấm **Đi tới ô nhập**. Ứng dụng cuộn đến đúng ô và đặt con trỏ ở đó. Điền xong, kiểm tra lại rồi bấm **Xuất Word…**.

Ứng dụng yêu cầu hoàn tất các trường bắt buộc trước khi xuất. Nếu đã sửa tệp Word và bỏ một thẻ được khai báo bắt buộc, mở lại cấu hình của mẫu để bỏ chọn thẻ đó hoặc thêm lại thẻ vào Word. Cấu hình được lưu cùng hồ sơ và có trong bản sao lưu.

### Bộ biểu mẫu theo quy trình

1. Tick những mẫu thường dùng chung. Trong ngăn **Biểu mẫu Word**, bấm **Bộ mẫu → Tạo bộ…** và nhập tên quy trình, ví dụ **Tiếp nhận hồ sơ**. Trong cửa sổ này có thể thêm mẫu hoặc bỏ mẫu khỏi bộ.
2. Chọn mẫu trong danh sách và dùng **Lên** hoặc **Xuống** để đặt thứ tự. Ứng dụng xuất từ trên xuống. Bấm **Lưu bộ**.
3. Lần sau, chọn tên bộ trong danh sách thả xuống của ngăn **Biểu mẫu Word**. Các mẫu được tick tự động. Bấm **Xuất Word…** để xuất theo thứ tự đã lưu.

Dùng **Bộ mẫu → Sửa bộ đang chọn…** để đổi tên, thay mẫu hoặc sắp xếp lại. Khi tạo hoặc sửa bộ, nhập tên mẫu hoặc tên nhóm vào ô tìm kiếm để lọc danh sách mẫu có thể thêm. Có thể gõ tiếng Việt có dấu hoặc không dấu. **Xóa bộ đang chọn…** chỉ xóa cấu hình bộ. Nếu đổi ô tick sau khi chọn một bộ, ứng dụng chuyển sang **Chọn mẫu thủ công** và giữ bộ đã lưu. Nếu tệp trong bộ đã bị xóa, đổi tên hoặc chuyển nhóm, hãy sửa danh sách mẫu của bộ trước khi xuất.

## 4. Nhập nhiều hồ sơ từ Excel hoặc CSV

1. Thêm ít nhất một biểu mẫu có trường cần nhập. Chọn **Hồ sơ → Tạo tệp Excel mẫu…** nếu cần bảng với các tiêu đề sẵn. Nếu dùng Excel, đặt dữ liệu trên trang tính đầu tiên và đặt cột mã có số 0 ở đầu ở định dạng **Văn bản**.
2. Chọn **Nhập Excel/CSV…** hoặc `Ctrl+I`, rồi chọn tệp.
3. Đối chiếu cách ghép từng cột với trường của biểu mẫu. Ở màn hình xem trước, chọn những dòng cần nhập và cách xử lý hồ sơ trùng tên. Nếu có **Báo cáo dòng/cột**, dùng số dòng và địa chỉ cột để tìm ô cần sửa.
4. Xác nhận số dòng cần áp dụng. Ứng dụng tạo bản sao JSON trước khi ghi. Nếu bảng vượt phạm vi xem trước, chia tệp hoặc xác nhận chỉ nhập phần đã xem.

Mỗi lượt đọc tối đa **5.000 dòng dữ liệu** và **256 cột**. Excel quét tối đa 20.000 dòng vật lý trên trang tính đầu tiên. CSV tối đa 16 MiB. Nếu ứng dụng báo dữ liệu đã thay đổi sau khi xem trước, mở lại và kiểm tra lại lô nhập trước khi xác nhận.

### Xuất các chỉnh sửa về Excel

1. Mở hồ sơ cần điền rồi chọn **Hồ sơ → Xuất cập nhật Excel…**. Chọn tệp `.xlsx`, trang tính và dòng tiêu đề. Nếu hồ sơ có tệp liên kết còn truy cập được, ứng dụng điền sẵn tệp và trang tính đó.
2. Kiểm tra các cột đã ghép rồi bấm **Tiếp tục**. Word Support ưu tiên cách ghép đã lưu từ những lần xuất trước và lần nhập tệp liên kết. Các cột còn lại được ghép theo tiêu đề. Bạn có thể sửa cách ghép hoặc bỏ qua cột. Khi xuất bản sao, cách ghép cũng được lưu cho bản sao đó.
3. Ứng dụng tìm dòng theo mã hồ sơ. Nếu chỉ tìm được theo tên hoặc có nhiều dòng trùng mã, chọn dòng trong danh sách. Nếu chưa khớp dòng nào, chọn một dòng có sẵn hoặc **Thêm dòng mới**.
4. Xem trước các ô thay đổi rồi bấm **Cập nhật tệp gốc** để ghi trực tiếp vào bảng đã chọn. Dùng **Xuất bản sao…** nếu cần một tệp riêng.

Word Support giữ định dạng của ô Excel và ghi ngày, giờ, số tiền hoặc phần trăm theo kiểu dữ liệu tương ứng. Dòng mới ưu tiên định dạng đặt sẵn, sau đó lấy định dạng theo dòng dữ liệu liền trước hoặc theo cột. Mã và CCCD giữ số 0 đầu. Trường trống trong hồ sơ giữ nguyên giá trị Excel. Ô không thể chuyển theo định dạng đích, ô công thức, ô gộp không chứa giá trị và ô bị khóa được báo trong bản xem trước. Nếu tệp thay đổi trong lúc xem trước, mở lại tệp để đối chiếu. Với bảng có dòng tổng cộng hoặc cột tính toán, hãy thêm dòng trong Excel rồi dùng Word Support để cập nhật dòng vừa thêm.

## 5. Sao lưu, khôi phục và nâng cấp

1. Lưu hồ sơ đang sửa. Vào **Dữ liệu → Tạo bản sao lưu…** và lưu tệp `.wsbackup` ở nơi có quyền truy cập phù hợp. Bản sao chứa hồ sơ, thiết lập ghép cột, bộ biểu mẫu, trường bắt buộc, lựa chọn và biểu mẫu Word. Giữ riêng các tệp nhập và tài liệu đã xuất.
2. Khi cần khôi phục, chọn **Dữ liệu → Khôi phục từ bản sao…**. Chọn tệp, kiểm tra số hồ sơ và mẫu trên màn hình xem trước rồi xác nhận một thư mục mới.
3. Mở dữ liệu vừa khôi phục bằng đường dẫn thư mục đó. Thay đường dẫn trong lệnh dưới đây bằng thư mục bạn đã chọn.

```powershell
.\.venv\Scripts\python.exe main.py --workspace 'C:\DuLieuRieng\WordSupport-PhucHoi'
```

Bản Portable mặc định dùng thư mục chứa EXE. Bản chạy từ mã nguồn dùng thư mục dự án nếu có kho hồ sơ hoặc mẫu, và dùng `%LOCALAPPDATA%\WordSupport` nếu chưa có kho. Cả hai hỗ trợ `--workspace` với mức ưu tiên cao hơn biến môi trường `WORD_SUPPORT_HOME`. Nếu từng dùng bản thử PySide6, có thể mở kho cũ bằng lệnh sau.

```powershell
.\.venv\Scripts\python.exe main.py --workspace "$env:LOCALAPPDATA\WordSupport-PySide6"
```

Trước khi nâng cấp, tạo bản sao lưu rồi giải nén bản mới vào thư mục riêng. Mở bản mới với dữ liệu đã khôi phục để đối chiếu số hồ sơ, số mẫu và thử xuất một tài liệu trước khi chuyển sang dữ liệu đang dùng. Giữ lại gói cũ và bản sao để quay lui khi cần.

## 6. Giao diện và phím tắt

Chọn **Giao diện → Sáng**, **Tối** hoặc **Theo hệ thống**. Lựa chọn có hiệu lực ngay và được lưu cho lần mở sau. Có thể ẩn hoặc hiện ngăn **Biểu mẫu Word** từ menu **Biểu mẫu**.

Trong ngăn **Hồ sơ đã lưu**, tìm theo tên có dấu hoặc không dấu, lọc theo liên kết Excel và chọn thứ tự đã lưu, A–Z hoặc Z–A. Ngăn **Biểu mẫu Word** hỗ trợ tìm theo tên hoặc nhóm và lọc theo trạng thái. Khi mở ứng dụng, tất cả mẫu bắt đầu ở trạng thái bỏ tick. Bấm **Thu gọn tất cả** để đóng các nhóm mà vẫn giữ các mẫu đã tick. **Chọn tất cả** chọn các mẫu khớp bộ lọc. **Bỏ chọn** xóa toàn bộ dấu tick, kể cả ở các mẫu đang ẩn. **Xuất Word** dùng mọi mẫu đã tick.

Khi thêm hoặc xuất nhiều mẫu, **Dừng sau tệp hiện tại** giữ các tệp đã hoàn tất. Trong lúc sao lưu, khôi phục hoặc tạo tệp Excel cập nhật, **Hủy** có hiệu lực trước khi ghi kết quả vào đích.

| Phím | Thao tác |
| --- | --- |
| `Ctrl+O` | Tìm hồ sơ. Nhấn `↓` để vào danh sách và `Enter` để mở. |
| `Ctrl+N` / `Ctrl+S` | Tạo hoặc lưu hồ sơ. |
| `Ctrl+I` / `Ctrl+E` | Nhập Excel/CSV hoặc xuất Word. |
| `F6` / `Shift+F6` | Chuyển giữa danh sách hồ sơ, ô nhập và mẫu Word. |
| `Space` | Bật hoặc tắt ô tick đang chọn. |
| `Ctrl+Enter` | Xác nhận trong hộp thoại ghép cột hoặc xem trước lô nhập. |

Khi cần chẩn đoán, chạy `.\Word_Support.exe --verbose` và xem `Logs/Word_Support.log`. Bản chạy từ mã nguồn hỗ trợ `main.py --verbose` để in các thông tin này trên cửa sổ lệnh. Đo hiệu năng bằng dữ liệu tổng hợp với `.\.venv\Scripts\python.exe -B -X utf8 -m scripts.benchmark_performance`.

## Kiểm tra gói tải về

Đặt ZIP và tệp `.sha256` từ cùng nguồn phát hành trong một thư mục. Ví dụ dưới đây dùng bản 1.3.0.

```powershell
$package = Get-Item -LiteralPath '.\Word_Support_v1.3.0_Windows_x64_Portable.zip'
$expected = (Get-Content -LiteralPath ($package.FullName + '.sha256') -Raw).Split(' ')[0]
$actual = (Get-FileHash -LiteralPath $package.FullName -Algorithm SHA256).Hash
if ($actual -ne $expected) { throw 'SHA-256 không khớp. Hãy tải lại gói.' }
Expand-Archive -LiteralPath $package.FullName -DestinationPath '.\WordSupport-1.3.0'
```

Gói phát hành chứa ứng dụng, kho mẫu trống và hướng dẫn. Hồ sơ và biểu mẫu nghiệp vụ được bàn giao riêng. Xem [hướng dẫn build](docs/BUILD_GUIDE.md) và [ghi chú phát hành](CHANGELOG.md).
