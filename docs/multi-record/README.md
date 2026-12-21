# Multi-Record Merge

Word Support có thể điền nhiều hồ sơ vào cùng một tệp Word. Mỗi vị trí trong mẫu được gán một hồ sơ đã lưu. Hồ sơ có cùng họ tên được phân biệt bằng ngày sinh và mã hồ sơ rút gọn.

## Thiết kế và sử dụng mẫu

1. Chèn `{{record1.Họ và tên}}` cho người thứ nhất và `{{record2.Họ và tên}}` cho người thứ hai. Có thể dùng thêm `record3`, `record4` và các chỉ số nguyên dương khác. Mẫu dùng `record1` và `record3` chỉ yêu cầu hai vị trí đó.
2. Dùng tên trường đang lưu trong hồ sơ, giữ nguyên dấu tiếng Việt. Tên trường được phép chứa dấu chấm. Viết tiền tố `record` bằng chữ thường. Chương trình bỏ khoảng trắng quanh dấu chấm, chuẩn hóa số 0 ở đầu chỉ số và báo xung đột nếu tên đã lưu trùng với thẻ có nguồn.
3. Đặt trọn thẻ trong một đoạn văn, ô bảng, đầu trang hoặc chân trang. Word có thể chia ký tự của thẻ thành nhiều phần định dạng trong cùng đoạn.
4. Chọn mẫu trong Word Support rồi bấm **Chọn nguồn và xuất Word…**. Chọn hồ sơ theo từng vị trí. Bấm **Kiểm tra dữ liệu** để xem các trường thiếu và điều kiện cần sửa. **Mở hồ sơ** quay về màn hình chính để bổ sung thông tin. Sau khi sửa, mở lại luồng xuất. **Làm mới hồ sơ** cập nhật danh sách nếu kho thay đổi khi đang chọn.
5. Với nhiều mẫu có cùng tập vị trí, dùng **Dùng nguồn này cho mẫu khác** và xác nhận danh sách trước khi áp dụng. Mỗi mẫu vẫn được kiểm tra theo cấu hình riêng.
6. Mở **Trường bắt buộc** của mẫu để đặt quy tắc theo nhóm **Thông tin chung**, **Record1**, **Record2** hoặc vị trí khác. Mặc định mỗi vai trò yêu cầu một hồ sơ khác nhau. Khi thiết kế mẫu có thể dùng cùng một hồ sơ ở nhiều vai trò, bật tùy chọn tương ứng trong cấu hình mẫu. Người dùng sẽ thấy cảnh báo và phải xác nhận khi xuất.

| Cú pháp | Kết quả |
| --- | --- |
| `{{record1.Họ và tên}}` | Họ tên từ hồ sơ gán cho vị trí thứ nhất |
| `{{record2.Họ và tên \| trim \| title}}` | Chuỗi định dạng áp dụng cho hồ sơ thứ hai |
| `{{record1.Ngày sinh +18y \| longday}}` | Ngày đủ 18 tuổi của người thứ nhất |
| `{{record2.Ngày sinh \| age(@"record1.Ngày lập")}}` | Tuổi của người thứ hai tại ngày tham chiếu từ hồ sơ thứ nhất |
| `{{record2.Số tiền \| moneytext}}` | Số tiền từ hồ sơ thứ hai bằng chữ |
| `{{record2.Nghề nghiệp \| default("Chưa xác định")}}` | Giá trị dự phòng cho trường trống. Quy tắc bắt buộc vẫn được áp dụng. |
| `{{Điều tra viên}}`, `{{today +1 \| longday}}` | Trường đang nhập trên màn hình chính và biến hệ thống |

Nếu hồ sơ đang mở được chọn vào một vị trí, bản nháp của hồ sơ đó được dùng cho vị trí ấy và được gắn nhãn **Dữ liệu đang nhập**. Các vị trí khác dùng dữ liệu đã lưu. Khi xuất nhiều mẫu, toàn bộ tác vụ dùng cùng một thời điểm tham chiếu. Word Support đọc phiên bản dữ liệu tại bước chốt nguồn và giữ nguyên ảnh chụp đến hết tác vụ.

## Minh họa

Ảnh giao diện được chụp từ Qt trên Windows. Tất cả tên, ngày sinh và CCCD trong ảnh và hai tài liệu bên dưới đều là giả lập.

- [Ảnh chọn hồ sơ](Chon-nguon.png)
- [Biểu mẫu Word có thẻ Multi-Record](Bieu-mau-mau.docx)
- [Tệp Word xuất thử](Ket-qua-xuat-mau.docx)
- [Báo cáo kiến trúc, kiểm thử và đóng gói](BAO-CAO.md)
