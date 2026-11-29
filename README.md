# Word Support

Ứng dụng desktop để lưu hồ sơ, nhập danh sách từ Excel hoặc CSV và sinh tài liệu Word từ các biểu mẫu chứa thẻ như `{{Họ và tên}}`. Ứng dụng chạy cục bộ và lưu hồ sơ trong JSON.

## Cài đặt trên Windows

Cài Python có Tcl/Tk, giải nén mã nguồn vào máy và chạy các lệnh sau từ thư mục ứng dụng. Bản này được kiểm thử với Python 3.15 trên Windows.

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m pip check
.\.venv\Scripts\python.exe main.py
```

Có thể tạo và đọc tệp `.docx` mà không cần cài Word. Để chuyển mẫu `.doc` cũ, cần LibreOffice hoặc Microsoft Word trên Windows. Sau khi chuyển, mở tài liệu để kiểm tra bố cục.

## Dữ liệu và triển khai

- Mặc định, ứng dụng dùng `data.json` và thư mục `Templates` cạnh `main.py`. Đặt biến môi trường `WORD_SUPPORT_HOME` thành thư mục hồ sơ riêng nếu cần tách dữ liệu khỏi mã nguồn. Thư mục này cần được cấp quyền đọc và ghi cho tài khoản chạy ứng dụng.
- Khi nâng cấp, sao lưu `data.json` và `Templates` trước. Ứng dụng đọc `du_lieu.json` cũ khi thiếu `data.json` và ghi dữ liệu vào `data.json` khi lưu. Tệp cũ vẫn dùng được để đối chiếu.
- JSON, bản sao `.bak`, tệp nhập và tài liệu đã xuất có thể chứa dữ liệu cá nhân. Phân quyền thư mục theo người sử dụng và sao lưu vào nơi có kiểm soát truy cập. Khi phân phối, dùng mã nguồn và các mẫu đã được duyệt, đồng thời loại trừ dữ liệu hồ sơ, tài liệu xuất và tệp tạm. Một số tệp dữ liệu và cache đã được Git theo dõi từ trước. Quy tắc ignore áp dụng cho các tệp mới.
- Dùng thư mục dữ liệu cục bộ cho mỗi bản cài. Nếu ứng dụng báo dữ liệu trên đĩa đã thay đổi, mở lại để đọc bản mới nhất trước khi ghi. Nếu báo file hỏng, giữ lại bản gốc để khôi phục từ bản sao.
- Một lượt nhập xử lý tối đa 5.000 dòng dữ liệu và 256 cột. Tệp CSV tối đa 16 MiB. Tệp Office có giới hạn 128 MiB trước và sau giải nén. Chia tệp lớn thành nhiều phần.
- Chạy kiểm thử hồi quy trước khi phát hành.

```powershell
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
```

## Gói phát hành

Chạy `py -B scripts/build_release.py` để tạo `dist/word-support.zip`. Gói gồm mã nguồn, danh sách thư viện cần cài, hướng dẫn và bộ kiểm thử tổng hợp. Sau khi giải nén, làm theo phần cài đặt và dùng nút Thêm biểu mẫu để nạp các tệp Word đã được duyệt.
