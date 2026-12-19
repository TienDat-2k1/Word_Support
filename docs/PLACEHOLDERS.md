# Cú pháp placeholder

Viết `{{Nguồn [phép tính] | formatter1 | formatter2}}`. Phép tính và mỗi formatter là tùy chọn. Các formatter chạy từ trái sang phải. Một trường có thể xuất hiện nhiều lần với định dạng khác nhau và chỉ cần nhập một lần.

## Biến hệ thống và phép tính

| Cú pháp | Kết quả |
| --- | --- |
| `{{today}}` | Ngày cục bộ của tác vụ, dạng `dd/mm/yyyy`. |
| `{{longday}}` | Ngày cục bộ dạng `ngày dd tháng mm năm yyyy`. |
| `{{day}}`, `{{month}}`, `{{year}}` | Ngày, tháng hoặc năm cục bộ. |
| `{{today+1}}`, `{{today +1}}`, `{{today + 1}}`, `{{ today + 1 }}` | Bốn cách cùng cộng một ngày. Dấu trừ lùi ngày. |
| `{{today +7d}}`, `{{today +2w}}`, `{{today +1m}}`, `{{today +1y}}` | Cộng ngày, tuần, tháng hoặc năm. Đơn vị mặc định là ngày. |
| `{{longday -30}}`, `{{longday +1m}}` | Kết quả phép tính ở dạng ngày viết bằng chữ. |
| `{{Ngày tiếp nhận +1m | longday}}` | Cộng một tháng vào trường Ngày tiếp nhận rồi đổi định dạng. |
| `{{Ngày sinh +18y}}` | Cộng 18 năm vào trường Ngày sinh. |

Phép tính dùng lịch thông thường. Khi tháng đích không có ngày tương ứng, dùng ngày cuối tháng. Bản xem trước, các tệp trong cùng lô và các lượt thử lại đều dùng ngày lấy khi bắt đầu lô. Tên trường trùng với biểu thức được ưu tiên nếu đã có trong hồ sơ hoặc trong cấu hình trường bắt buộc.

## Formatter ngày tháng

| Tên | Kết quả với `05/03/2001` | Thành phần cần có |
| --- | --- | --- |
| `date` | 05/03/2001 | Ngày, tháng, năm |
| `day` | 05 | Ngày, tháng, năm |
| `month` | 03 | Tháng, năm |
| `year` | 2001 | Năm |
| `longday` | ngày 05 tháng 03 năm 2001 | Năm. Tháng và ngày xuất hiện khi có dữ liệu. |
| `weekday` | Thứ hai | Ngày, tháng, năm |
| `daymonth` | 05/03 | Ngày, tháng, năm |
| `monthyear` | 03/2001 | Tháng, năm |
| `iso` | 2001-03-05 | Ngày, tháng, năm |
| `shortyear` | 01 | Năm |

`{{Ngày sinh | longday}}` nhận `5/3/2001`, `03/2001` và `2001`. Hai trường hợp sau lần lượt in `tháng 03 năm 2001` và `năm 2001`. Mọi phép cộng hoặc trừ cần ngày đầy đủ. Ứng dụng cũng nhận ngày ISO `yyyy-mm-dd` khi dùng phép tính hoặc formatter ngày. Có thể nối formatter văn bản sau formatter ngày, ví dụ `{{today +7d | longday | capitalize}}`.

## Formatter văn bản

| Tên | Ví dụ |
| --- | --- |
| `upper` | `Nguyễn Văn An` → `NGUYỄN VĂN AN` |
| `lower` | `Nguyễn Văn An` → `nguyễn văn an` |
| `title` | `nGUYỄN vĂN aN` → `Nguyễn Văn An` |
| `capitalize` | `tôi đã gửi UBND.` → `Tôi đã gửi UBND.` |
| `trim` | Bỏ khoảng trắng ở hai đầu văn bản. |
| `normalize_space` | Gộp khoảng trắng liên tiếp trên mỗi dòng và giữ các dấu xuống dòng. |

Ví dụ kết hợp `{{Họ và tên | trim | title}}`, `{{Địa chỉ | normalize_space | title}}` và `{{Ngày sinh | longday | upper}}`.

## Đối chiếu mẫu cũ

| Cú pháp cũ | Cú pháp chuẩn | Tương thích |
| --- | --- | --- |
| `{{Họ và tên}}` | `{{Họ và tên}}` | Tiếp tục dùng. |
| `{{today}}`, `{{day}}`, `{{month}}`, `{{year}}` | Giữ nguyên | Tiếp tục dùng. |
| `{{Ngày sinh | ngày}}`, `{{Ngày sinh | d}}` | `{{Ngày sinh | day}}` | Hai bí danh cũ vẫn dùng được. |
| `{{Ngày sinh | tháng}}`, `{{Ngày sinh | m}}` | `{{Ngày sinh | month}}` | Hai bí danh cũ vẫn dùng được. |
| `{{Ngày sinh | năm}}`, `{{Ngày sinh | y}}` | `{{Ngày sinh | year}}` | Hai bí danh cũ vẫn dùng được. |
| `ngày {{Ngày sinh | ngày}} tháng {{Ngày sinh | tháng}} năm {{Ngày sinh | năm}}` | `{{Ngày sinh | longday}}` | Cách mới hiển thị theo độ chính xác thực tế của dữ liệu. |
| `{{today | năm}}` | `{{today | year}}` | Bí danh cũ vẫn dùng được. |
| `{{Họ và tên | capitalize each word}}` | `{{Họ và tên | title}}` | Cả hai cách được hỗ trợ. |

Sau khi sửa mẫu trong Word, lưu tệp rồi nhấn **F5** hoặc **Kiểm tra lại**. Báo cáo hiển thị vị trí, thẻ và đề xuất sửa nếu có.
