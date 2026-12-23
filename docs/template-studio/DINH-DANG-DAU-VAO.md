# Nâng cấp định dạng đầu vào của Template Studio

## Rà soát và thay đổi

Template Studio trước đây lọc theo `.docx` rồi đọc thẳng bằng python-docx. Luồng **Thêm biểu mẫu trực tiếp** đã có dịch vụ chuyển DOC cục bộ, nhưng Studio chưa gọi dịch vụ đó. Trong kho mẫu hiện tại có một tệp DOC Word 97–2003 và một tệp mang đuôi `.doc` thực chất là DOCX.

| Tệp | Vai trò |
| --- | --- |
| `src/services/word_input_service.py` | Kiểm tra cấu trúc và phần mở rộng, chuẩn bị DOCX làm việc, kiểm tra kết quả chuyển. |
| `src/services/word_compound_file.py` | Xác thực gói CFB và phần đầu tài liệu Word 97–2003, nhận biết tệp mã hóa hoặc có mật khẩu trước khi gọi trình chuyển. |
| `src/services/converter_service.py` | Tái sử dụng trình chuyển cục bộ cho cả hai luồng. Studio ưu tiên Word COM, có thể thử LibreOffice Headless khi Word không chuyển được. |
| `src/services/template_studio_service.py`, `src/services/template_studio_document.py` | Nhận DOCX làm việc vào bộ phân tích hiện có. Kiểm tra mã băm của tệp người dùng đã chọn trước khi lưu. |
| `src/ui_pyside/template_studio.py` | Bộ lọc theo công cụ cài trên máy, thông báo chuyển DOC, xác nhận DOCM, tiến trình và hủy. |
| `tests/test_word_input.py` | Kiểm thử nhận diện tệp, kết quả sai định dạng, cache, luồng giao diện, hủy và quá hạn. |

DOCX đi thẳng vào bộ phân tích sau khi xác thực gói. Với DOTX, chỉ manifest kiểu nội dung trong gói Word được đổi. Với các định dạng cần chuyển, Studio đưa bản sao vào một thư mục tạm riêng, kiểm tra DOCX đầu ra rồi dọn thư mục trước khi trả kết quả. Phiên đang mở giữ DOCX đã đọc trong bộ nhớ. Đổi formatter, đổi ánh xạ hoặc phân tích lại cùng nội dung không gọi lại trình chuyển đổi. Mẫu chỉ vào kho `Templates` khi người dùng chọn lưu.

Word COM mở bản sao ở chế độ đọc, tắt macro và cập nhật liên kết OLE khi mở. LibreOffice dùng cấu hình độc lập cho mỗi lần chuyển, với mức bảo mật macro rất cao và chế độ không cập nhật liên kết Writer khi đọc tài liệu. [Bảo mật macro trong Word](https://learn.microsoft.com/office/vba/api/word.application.automationsecurity) · [Cập nhật liên kết khi mở trong Word](https://learn.microsoft.com/en-us/office/vba/api/word.options.updatelinksatopen) · [Bảo mật macro trong LibreOffice](https://help.libreoffice.org/latest/en-US/text/shared/optionen/macrosecurity_sl.html) · [Cập nhật liên kết trong Writer](https://help.libreoffice.org/latest/en-GB/text/shared/optionen/01040900.html?DbPAR=BASE&System=WIN)

## Kiểm thử

- **117 ca hồi quy** qua, gồm các ca mới về DOCX mang đuôi DOC, DOTX, định dạng khai báo sai, PDF, tệp rỗng, DOC có mật khẩu, gói Office mã hóa, DOCM cần đồng ý và đầu ra còn VBA.
- Kiểm thử nhánh thiếu trình chuyển đổi, hủy trước khi vào trình chuyển, hủy tác vụ đang chạy, quá thời gian và dọn thư mục làm việc. Với DOC bị khóa độc quyền, Studio báo lỗi truy cập. Sau khi nhả khóa, tài liệu được nhận diện bình thường và tệp gốc giống từng byte.
- Đã chuẩn hóa và xuất Word thành công từ **DOC Word 97–2003, RTF, DOTX và DOCM**. DOC, RTF và DOCM đi qua Microsoft Word 16.0 trên phiên Windows chạy được COM. Mẫu thử giữ chữ đậm ở nhãn, chữ nghiêng và gạch chân ở vùng nhập, bảng gộp, ảnh, khổ giấy, căn lề, tab stop, đầu/chân trang và nội dung sau ngắt trang. Word biểu diễn một ảnh của DOC bằng VML sau khi chuyển và vẫn giữ tài nguyên ảnh trong gói.
- Đã hủy tác vụ trong lúc phiên Word COM riêng đang chạy. Tiến trình của tác vụ đã dừng, thư mục làm việc được dọn và tệp DOC gốc giống từng byte.
- LibreOffice không có trên máy nghiệm thu. Kiểm thử tự động kiểm tra việc gọi và xác thực kết quả của nhánh LibreOffice bằng tiến trình giả lập. Kết quả chuyển thực tế bằng LibreOffice chưa đo.
- Bản QA Windows Portable được đóng gói từ kho phụ thuộc cục bộ, kiểm tra SHA-256 và chạy EXE sau khi giải nén. Bộ kiểm thử giao diện qua các mức DPI 100%, 125%, 150% và 200%.

## Hiệu năng DOCX

Đo 19 lần đọc và nhận diện hai trường trong DOCX tổng hợp 2.000 đoạn trên Windows 11 x64, Python 3.15.2. Cùng fixture và hàm đo được dùng trước và sau thay đổi.

| Chỉ số | Trước | Sau |
| --- | ---: | ---: |
| Trung vị | 99,7 ms | 98,1 ms |
| p95 | 160,2 ms | 117,4 ms |

## Giới hạn

Microsoft Word hoặc LibreOffice phải được cài cục bộ để chuyển DOC Word 97–2003, RTF và DOCM. Chuyển đổi có thể làm thay đổi cách biểu diễn nội bộ của ảnh, font hoặc bố cục ngắt trang. Khung xem trước là văn bản trích xuất. Tài liệu có bố cục quan trọng cần được đối chiếu trong trình soạn thảo sau chuyển đổi.
