# Ghi chú phát hành Word Support

## 1.0.0

- Đọc được hồ sơ từ `du_lieu.json` khi thiếu `data.json`. Lần lưu đầu tiên tạo tệp chính và giữ nguồn cũ để đối chiếu.
- Bản cài mới trên Windows lưu dữ liệu trong thư mục theo tài khoản. Bản cài cũ giữ đường dẫn tương thích và có thể chọn thư mục qua `WORD_SUPPORT_HOME`.
- Menu **Dữ liệu** hỗ trợ tạo bản sao có SHA-256, xem trước và khôi phục vào một thư mục riêng.
- Gói Windows dùng Python 3.15 x64 có Tcl/Tk. Phụ thuộc trực tiếp và gián tiếp được cố định theo bộ đã kiểm thử.

### Nâng cấp

Tạo bản sao hồ sơ và thư mục mẫu trước khi chuyển phiên bản. Giải nén gói vào thư mục ứng dụng mới và dùng `WORD_SUPPORT_HOME` để chọn thư mục dữ liệu hiện hành hoặc bản phục hồi đã xác minh.

### Quay lui

Giữ gói và mã SHA-256 của bản trước. Khi cần quay lui, dừng ghi, tạo bản sao riêng của dữ liệu hiện tại và đối chiếu dữ liệu phát sinh. Khởi chạy bản trước bằng một thư mục phục hồi riêng đã thử mở thành công. Xem hướng dẫn trong README để kiểm tra hồ sơ, lựa chọn và mẫu trước khi dùng lại.
