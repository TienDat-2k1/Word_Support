# Template Studio

[Hướng dẫn Import Mode và Edit Mode, ảnh giao diện và kết quả nghiệm thu](NGHIEM-THU-EDIT-MODE.md)

[Kiểm toán Edit Mode, kiểm thử gián đoạn và kết quả gói QA](KIEM-TOAN-EDIT-MODE.md)

Template Studio chuẩn hóa DOCX trên máy. Ứng dụng đọc vùng điền trong văn bản Word, chèn thẻ như `<<Họ và tên | upper>>` và lưu tệp để dùng với **Xuất Word**. Khi chỉnh sửa hoặc sao chép thẻ, Studio dùng cú pháp `<< >>`. [Hướng dẫn cú pháp](../PLACEHOLDERS.md)

![Tìm trường và tìm trong tài liệu Template Studio](Studio-cap-nhat.png)

## Cách sử dụng

1. Chọn **Biểu mẫu → Thêm biểu mẫu… → Chuẩn hóa bằng Template Studio** rồi mở tài liệu Word gốc. Với DOC, Studio sẽ thông báo trước khi chuyển. Với DOCM, xác nhận tạo bản sao không macro. Khung **Bản gốc** hiển thị nội dung của bản DOCX làm việc sau chuyển đổi.
2. Bấm **Chọn trường…**, tìm và tick các trường cần ánh xạ rồi bấm **Thêm trường đã chọn**. Bộ lọc giữ nguyên các dấu tick khi bạn đổi từ khóa. Nếu đã khai báo nhóm record, dùng **Nguồn dữ liệu** để chọn nhóm trước khi tick. Bạn cũng có thể dán hoặc nhập danh sách trực tiếp, mỗi trường trên một dòng.

   ```text
   [Thông tin chung]
   - Họ và tên | upper
   - Ngày sinh | longday
   - Nơi thường trú
   - Nghề nghiệp | default("Chưa xác định")

   [record1]
   - Họ và tên

   [record2]
   - Họ và tên
   ```

3. Chọn **Cập nhật danh sách**. Các dòng hợp lệ xuất hiện ngay và dòng lỗi được ghi riêng dưới ô nhập. Ánh xạ của trường còn trong danh sách được giữ khi thêm hoặc đổi thứ tự trường. Nếu sửa formatter trong danh sách, xác nhận lại formatter cho vị trí đã chọn trước khi lưu. Dùng **Đọc lại tệp** khi tài liệu trên đĩa đã thay đổi.
4. Ô **Tìm trường, nhãn, nguồn…** lọc danh sách theo tên, bí danh và record, kể cả khi gõ không dấu. Bật **Chưa hoàn tất** để chuyển tới trường tiếp theo khi trường hiện tại được xác nhận. Dùng **Ctrl+F** để tìm trong văn bản Word và **F3 / Shift+F3** để chuyển giữa các kết quả.
5. Chọn trường và vị trí, kiểm tra formatter rồi bấm **Xác nhận ánh xạ**. Vùng có sẵn nội dung được hỏi lại trước khi thay. Khi cần chọn tay, bôi đen đoạn cần thay rồi bấm **Dùng vùng chọn**. Có thể chọn trọn một placeholder hợp lệ để chỉnh nó. **Hoàn tác** khôi phục ánh xạ trước đó. Trong **Tùy chọn ánh xạ**, bạn có thể tìm ứng viên trong đoạn đang xem hoặc đặt phạm vi đoạn cho từng record.
6. Dùng **Trường bắt buộc và kiểm tra dữ liệu** nếu biểu mẫu cần điều kiện nhập. Bấm **Kiểm tra biểu mẫu**, xử lý các lỗi cú pháp nếu có, rồi bấm **Lưu biểu mẫu** và chọn nhóm cùng tên mới. Nếu còn trường chưa ánh xạ, Studio sẽ hỏi trước khi lưu.

Có thể nhập `day, month, year` cho ngày hệ thống. Để điền năm từ trường ngày sinh của hồ sơ, nhập `Ngày sinh | year`. Khi vị trí chỉ chứa năm sinh, Studio gợi ý formatter `year`. Với ngày sinh đầy đủ, có thể chọn dạng `longday` hoặc tách thành ba thẻ.

**Quy tắc ánh xạ** cho phép tìm, thêm, sửa, xóa và bật hoặc tắt bí danh. Với một ứng viên có nhãn, dùng **Ghi nhớ nhãn cho lần sau** khi xác nhận. Quy tắc được lưu trong cấu hình ứng dụng khi mẫu lưu thành công.

## Phạm vi nhận diện

| Hỗ trợ | Cách xử lý |
| --- | --- |
| Danh sách Unicode | Gạch đầu dòng, dấu bullet, đánh số, trường có hoặc không có formatter, nhóm `recordN`, trường trùng trong cùng nguồn. |
| Nhãn Word | Tên chuẩn, bí danh, nhãn trong đoạn nhiều trường và tên theo vai trò, ví dụ “Ông/Bà … – điều tra viên”. Các vùng đã có nội dung và các nhãn như “Ngày cấp” cần xác nhận theo ngữ cảnh. |
| Vùng điền | Dấu chấm, gạch dưới, dấu cách, tab và tab leader, nhãn có dấu hai chấm để trống, nhiều trường trên một đoạn. |
| Đoạn và bảng | Nhãn qua nhiều run, vùng điền trong ô hoặc ô trống liền phải, ô gộp, bảng lồng nhau và đầu/chân trang hiện có. |
| Ngày sinh | Cụm “Sinh ngày … tháng … năm …” với một thẻ hoặc ba thẻ. |
| Nhiều hồ sơ | Tiêu đề Word có ghi rõ `recordN`, phạm vi do người dùng chọn và các ứng viên chưa rõ nguồn cần xác nhận. |
| Placeholder có sẵn | Giữ nguyên và kiểm tra bằng trình kiểm tra mẫu. Thay có chủ đích khi chọn đúng toàn bộ một thẻ hợp lệ. |

| Định dạng đầu vào | Xử lý offline |
| --- | --- |
| DOCX | Kiểm tra cấu trúc, sau đó đọc trực tiếp. DOCX hợp lệ mang đuôi `.doc` cũng đọc được và có thông báo về tên tệp. |
| DOTX | Tạo gói DOCX từ mẫu Word không macro. Giữ nguyên tài nguyên và nội dung Word trong quá trình chuyển. |
| DOC Word 97–2003, RTF | Dùng Word hoặc LibreOffice cục bộ để tạo DOCX. Các lựa chọn này hiện khi có công cụ phù hợp. |
| DOCM | Sau khi người dùng đồng ý, tạo DOCX không macro bằng Word hoặc LibreOffice rồi kiểm tra lại gói kết quả. |
| PDF | Sử dụng công cụ phù hợp để chuyển PDF sang Word trước. |

Tệp có mật khẩu cần được mở và lưu bản sao bỏ mật khẩu trước. Tài liệu scan cần nhập thủ công. Các đoạn có trường Word, hình vẽ, hộp chữ, liên kết, content control hoặc thay đổi đang theo dõi được bảo vệ khỏi thao tác chèn. Nếu trình kiểm tra báo thẻ lỗi trong những vùng này, hãy sửa bằng trình soạn thảo cục bộ trước khi lưu mẫu trong Studio.

Khung xem trước trình bày văn bản trích xuất, theo thứ tự đoạn và ô bảng. Để đối chiếu dàn trang và ngắt trang, hãy mở mẫu đã lưu trong trình soạn thảo Word. Placeholder dài hơn vùng trống có thể làm văn bản xuống dòng.

## Tệp nghiệm thu

Các tệp dùng dữ liệu minh họa. Trường **Nghề nghiệp** đã có nội dung trong tài liệu gốc nên được giữ nguyên và hiển thị là chưa ánh xạ.

- [DOCX gốc chưa có placeholder](01-Goc.docx)
- [DOCX đã chuẩn hóa, gồm hai record](02-Bieu-mau.docx)
- [DOCX xuất thử bằng Word Support](03-Xuat-thu.docx)
- [Kết quả rà soát, kiểm thử và benchmark](BAO-CAO.md)
- [Báo cáo nâng cấp định dạng đầu vào](DINH-DANG-DAU-VAO.md)
