# Word Support

Ứng dụng desktop để lưu hồ sơ, nhập danh sách từ Excel hoặc CSV và sinh tài liệu Word từ các biểu mẫu chứa thẻ như `{{Họ và tên}}`. Ứng dụng chạy cục bộ và lưu hồ sơ trong JSON.

## Cài đặt trên Windows

Dùng CPython 3.15 x64 có Tcl/Tk trên Windows. Kiểm tra SHA-256 và giải nén gói theo hướng dẫn bên dưới, rồi chạy các lệnh sau trong thư mục ứng dụng. Có thể cài và chạy bằng tài khoản người dùng thường.

```powershell
py -3.15 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --only-binary=:all: --no-deps -r requirements.txt
.\.venv\Scripts\python.exe -m pip check
.\.venv\Scripts\python.exe main.py
```

Có thể tạo và đọc tệp `.docx` mà không cần cài Word. Để chuyển mẫu `.doc` cũ, cần LibreOffice hoặc Microsoft Word trên Windows. Sau khi chuyển, mở tài liệu để kiểm tra bố cục.

## Dữ liệu và triển khai

- Bản cài mới trên Windows mặc định lưu vào `%LOCALAPPDATA%\WordSupport`. Nếu bản cài đã có `data.json`, `du_lieu.json` hoặc `Templates` cạnh ứng dụng, nó tiếp tục dùng thư mục đó. `WORD_SUPPORT_HOME` luôn được ưu tiên. Dùng thư mục cục bộ mà tài khoản chạy ứng dụng có quyền đọc và ghi.
- Khi nâng cấp, sao lưu `data.json`, `du_lieu.json` và `Templates` nếu có. Đặt tệp hồ sơ trong thư mục dữ liệu đang dùng, kể cả khi đã đặt `WORD_SUPPORT_HOME`. Khi có cả hai tệp, ứng dụng đọc `data.json`. Khi chỉ có `du_lieu.json`, lần lưu đầu tiên tạo `data.json` và giữ nguyên tệp cũ để đối chiếu.
- Nếu tệp được chọn bị hỏng, ứng dụng báo tên tệp và tạm chặn lưu hồ sơ. Giữ lại tệp lỗi, đối chiếu bản sao lưu trong một thư mục riêng, rồi mở lại ứng dụng sau khi khôi phục.
- JSON, mẫu Word, bản sao lưu, tệp nhập và tài liệu đã xuất có thể chứa dữ liệu cá nhân. Phân quyền thư mục theo người sử dụng. Khi phân phối, dùng mã nguồn và các mẫu đã được duyệt. Bàn giao hồ sơ và tài liệu xuất qua nơi lưu trữ riêng có kiểm soát truy cập.
- Dùng thư mục dữ liệu cục bộ cho mỗi bản cài. Nếu ứng dụng báo dữ liệu trên đĩa đã thay đổi, mở lại để đọc bản mới nhất trước khi ghi. Nếu báo file hỏng, giữ lại bản gốc để khôi phục từ bản sao.
- Tệp Office có giới hạn 128 MiB trước và sau giải nén.
- Chạy kiểm thử hồi quy trước khi phát hành.

```powershell
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
```

## Điều hướng và tiến trình

| Phím | Thao tác |
| --- | --- |
| `Ctrl+O`, `↑` / `↓`, `Enter` | Tìm hồ sơ, đi tới kết quả và mở hồ sơ đang trỏ tới. |
| `Ctrl+N` / `Ctrl+S` | Tạo hồ sơ mới hoặc lưu hồ sơ hiện tại. |
| `F6` / `Shift+F6` | Chuyển giữa danh sách hồ sơ, ô nhập và danh sách biểu mẫu. |
| `Tab` / `Shift+Tab`, `Space` | Di chuyển giữa các điều khiển và bật hoặc tắt biểu mẫu đang chọn. |
| `Ctrl+I` / `Ctrl+E` | Nhập Excel/CSV hoặc xuất Word. |
| `Ctrl+Enter` / `Esc` | Xác nhận khi ghép cột hoặc xem trước, hoặc đóng hộp thoại. |

Các trường tự cuộn vào tầm nhìn khi nhận focus. Thông báo tên hồ sơ và ngày cần sửa xuất hiện cạnh ô liên quan. Ứng dụng hỏi cách xử lý bản nháp trước khi chuyển sang hồ sơ khác, tạo hồ sơ mới hoặc đóng cửa sổ.

- **Nhập Excel/CSV** — dùng **Hủy** trong lúc đọc hoặc chuẩn bị xem trước. Sau khi xác nhận nhập, đợi ứng dụng sao lưu và ghi hồ sơ cùng thiết lập ghép cột.
- **Xuất Word** — dùng **Dừng sau tệp hiện tại** để hoàn tất tệp đang xử lý. Bảng kết quả phân biệt tệp đã xuất, mẫu lỗi và mẫu chưa xuất. Chọn **Tiếp tục mẫu chưa xuất** để dùng lại dữ liệu hồ sơ và thư mục của lượt đó.

## Nhập hồ sơ từ Excel hoặc CSV

1. Ghép cột theo tên trường của biểu mẫu. Màn hình ghép dùng địa chỉ A, B, C để phân biệt cột trùng tiêu đề. Mỗi trường chỉ nhận một cột.
2. Dùng số dòng gốc ở màn hình xem trước để đối chiếu. **Báo cáo dòng/cột** ghi rõ ô Excel báo lỗi, ô có thể đã mất số 0 đầu và giá trị bị bỏ qua. Với mã định danh, kiểm tra giá trị gốc và lưu cột ở dạng Text để giữ số 0 đầu.
3. Mỗi lượt đọc tối đa 5.000 dòng có dữ liệu và 256 cột. Excel quét tối đa 20.000 dòng vật lý trên trang tính đầu tiên. Nếu còn dữ liệu ngoài phạm vi quét, xác nhận **chỉ nhập phần đã đọc và xem trước** hoặc chia tệp thành nhiều phần. CSV lớn hơn 16 MiB và bảng vượt giới hạn cột cần được chỉnh lại trước khi nhập.
4. Kết quả ghi theo đúng dòng và cách xử lý trùng tên đã xác nhận. Hồ sơ và thiết lập ghép cột được ghi cùng nhau. Nếu phiên khác đã lưu dữ liệu, mở lại ứng dụng và xem trước một kế hoạch mới.

Mỗi lượt ghi tạo một bản `data.json.before-import*.bak` riêng cạnh tệp hồ sơ. Bản này chứa dữ liệu trước đợt nhập, gồm cả thiết lập ghép cột. Khi cần quay lui, giữ một bản sao của dữ liệu hiện tại, rồi sao chép tệp `.bak` đã chọn thành `data.json` trong một thư mục thử riêng. Mở thư mục đó qua `WORD_SUPPORT_HOME` để đối chiếu với dữ liệu hiện tại, đặc biệt là những hồ sơ phát sinh sau khi nhập. Bản sao chỉ chứa dữ liệu JSON. Dùng tính năng sao lưu ở phần tiếp theo để giữ cả biểu mẫu.

## Kiểm tra biểu mẫu và xuất Word

- Chọn **Kiểm tra biểu mẫu** để xem vị trí thẻ lỗi, trường còn trống và phạm vi điền. Các mẫu bị lỗi vẫn hiện trong danh sách. Đặt trọn thẻ như `{{Họ và tên}}` trong cùng một đoạn. Có thể đặt thẻ trong bảng, ô gộp, đầu/chân trang hoặc phần chữ của liên kết. Di chuyển thẻ khỏi hộp chữ, bình luận, chú thích hoặc vùng theo dõi thay đổi trước khi xuất.
- Dùng `{{Ngày sinh|ngày}}`, `{{Ngày sinh|tháng}}` hoặc `{{Ngày sinh|năm}}` để tách phần ngày. Dùng `{{today|năm}}` để tách ngày hệ thống. Nhập giá trị ngày hợp lệ như `29/02/2000` để các phần được điền đúng.
- Khi xuất, đối chiếu các trường sẽ để trống trước khi tiếp tục. Bảng kết quả ghi đường dẫn hoặc lý do lỗi cho từng mẫu. Sau khi sửa và lưu lại mẫu, chọn **Thử lại mẫu lỗi đã chọn** hoặc **Thử lại tất cả mẫu lỗi**. Lượt thử lại dùng thư mục xuất và dữ liệu hồ sơ của đợt đó. Nếu cần đổi dữ liệu hồ sơ hoặc nhập trường vừa thêm, đóng bảng kết quả, làm mới biểu mẫu rồi bắt đầu đợt xuất mới.
- Sao lưu các mẫu đã duyệt trước khi chỉnh sửa. Khi cần đối chiếu bố cục, phục hồi mẫu trước đó và xuất vào thư mục riêng.

### Kiểm chứng chuyển đổi DOC sang DOCX

| Bộ chuyển đổi | Kết quả G4 |
| --- | --- |
| Microsoft Word trên Windows | Chạy chuyển đổi thực với tệp DOC tổng hợp. DOCX mở và điền được thẻ, giữ đậm, lề trái, đầu/chân trang và bảng có ô gộp trong ca thử. |
| LibreOffice | Kiểm thử mô phỏng cách gọi với hồ sơ riêng, đầu ra hợp lệ, đầu ra lỗi và chuyển tiếp sang Word. Kiểm chứng bố cục thực cần máy đã cài LibreOffice. |

Khi thêm mẫu DOC, ứng dụng ưu tiên LibreOffice nếu có và kiểm tra khả năng đọc DOCX sau chuyển đổi. Dùng các tài liệu đã được duyệt và đối chiếu bố cục sau khi chuyển các mẫu đưa vào sử dụng.

## Sao lưu và khôi phục

1. Đóng các phiên Word Support khác và lưu hồ sơ đang soạn. Trong menu **Dữ liệu**, chọn **Tạo bản sao lưu**. Chọn thư mục sao lưu riêng ngoài kho Git, với quyền đọc và ghi giới hạn cho tài khoản quản lý hồ sơ và người được giao phục hồi. Giữ một bản ở vị trí độc lập với ổ lưu dữ liệu hiện hành.
2. Tệp `.wsbackup` chứa hồ sơ đã lưu, lịch sử, ghép cột, lựa chọn, mẫu `.docx` và `.doc` dưới `Templates`. Danh mục có phiên bản, kích thước và SHA-256 của từng tệp. Đây là định dạng ZIP có thể đọc trực tiếp, vì vậy hãy bảo vệ nó như hồ sơ gốc. Lưu riêng tệp nhập, tài liệu đã xuất, các bản `.bak` và bản sao lưu cũ theo chính sách lưu trữ.
3. Chọn **Dữ liệu → Khôi phục từ bản sao**, chọn tệp và xem số hồ sơ, số mẫu và số lựa chọn. Xác nhận một thư mục mới. Ứng dụng xác minh lại nội dung khi khôi phục và chỉ tạo thư mục đích sau khi ghi và kiểm tra xong.
4. Mở ứng dụng với `WORD_SUPPORT_HOME` trỏ tới thư mục mới để đối chiếu. Nên dùng đường dẫn tuyệt đối và giữ bản hiện hành trong suốt quá trình kiểm tra. Nếu muốn xem lại dữ liệu trước đó, chạy ứng dụng với đường dẫn cũ.

Ví dụ mở dữ liệu vừa phục hồi trong một phiên PowerShell riêng.

```powershell
$env:WORD_SUPPORT_HOME = 'C:\DuLieuRieng\WordSupport-PhucHoi'
.\.venv\Scripts\python.exe main.py
```

## Dữ liệu được Git theo dõi

Rà soát G1 tìm thấy `data.json` và 18 tệp `.pyc` đang được theo dõi. `data.json` xuất hiện trong hai commit ở lịch sử tham chiếu cục bộ `origin/main`. Quy tắc `.gitignore` áp dụng cho tệp mới, gồm cả bản sao `.wsbackup`.

Để ngừng theo dõi, trước hết tạo và thử khôi phục một bản sao ở ngoài kho. Sau đó rà soát một thay đổi riêng dùng `git rm --cached` cho đúng danh sách tệp, kiểm tra chỉ mục và xác nhận tệp cục bộ vẫn có thể mở. Người dùng của các bản sao kho khác cần sao lưu trước khi nhận commit loại bỏ tệp. Nếu cần xử lý dữ liệu trong lịch sử, xác định phạm vi nhánh, tag, bản sao từ xa, bản sao cá nhân và quyền truy cập trước khi thống nhất cách xử lý với người quản lý kho. Việc bỏ theo dõi trong một commit áp dụng từ commit đó trở đi.

## Gói phát hành

Nhận ZIP và tệp `.sha256` từ cùng nguồn phát hành tin cậy. Đặt hai tệp cạnh nhau và kiểm tra SHA-256 trước khi giải nén. Ví dụ với bản 1.0.0.

```powershell
$package = Get-Item -LiteralPath '.\word-support-1.0.0-windows.zip'
$expected = (Get-Content -LiteralPath ($package.FullName + '.sha256') -Raw).Split(' ')[0]
$actual = (Get-FileHash -LiteralPath $package.FullName -Algorithm SHA256).Hash
if ($actual -ne $expected) { throw 'SHA-256 không khớp, hãy lấy lại gói từ nguồn phát hành.' }
Expand-Archive -LiteralPath $package.FullName -DestinationPath '.\WordSupport-1.0.0'
```

Mở thư mục vừa giải nén, làm theo phần cài đặt rồi chọn **Thêm biểu mẫu** để nạp tệp Word đã được duyệt. Gói phân phối mã nguồn, hướng dẫn, danh sách phụ thuộc và kiểm thử tổng hợp. Hồ sơ và mẫu được bàn giao riêng theo quyền truy cập.

### Dựng và nghiệm thu

Cập nhật `VERSION` và `CHANGELOG.md` khi phát hành nội dung mới. Script kiểm tra danh mục tệp cho phép và tạo ZIP cùng SHA-256 tại `dist/<phiên bản>/`. Các phiên bản cũ được giữ theo thư mục riêng.

```powershell
$archive = py -3.15 -B scripts/build_release.py
py -3.15 -B scripts/build_release.py --verify $archive
py -3.15 -B scripts/check_release.py $archive
```

Lệnh nghiệm thu giải nén vào thư mục tạm, cài bộ phụ thuộc đã cố định vào venv mới, chạy hồi quy và khởi chạy `main.py` để kiểm tra nhập Excel và xuất Word bằng hồ sơ giả. Có thể dùng `--wheelhouse <thư mục wheel>` để chạy ngoại tuyến. Quy trình GitHub Actions trên Windows bổ sung kiểm tra lỗ hổng phụ thuộc và lưu gói đạt yêu cầu từ nhánh `main`.

### Nâng cấp và quay lui

1. Lưu bản sao hồ sơ và mẫu, giữ ZIP và SHA-256 của phiên bản đang dùng. Giải nén bản mới vào thư mục ứng dụng riêng.
2. Mở bản mới với bản sao dữ liệu trong thư mục thử, đối chiếu số hồ sơ, mẫu và một tài liệu xuất. Chọn thư mục dữ liệu hiện hành sau khi kiểm tra đạt.
3. Khi cần quay lui, dừng ghi và giữ bản sao dữ liệu của bản mới nhất. Khôi phục dữ liệu tương thích vào thư mục riêng, đối chiếu các hồ sơ phát sinh, rồi chạy bản cũ với `WORD_SUPPORT_HOME` trỏ tới thư mục đã kiểm tra.
