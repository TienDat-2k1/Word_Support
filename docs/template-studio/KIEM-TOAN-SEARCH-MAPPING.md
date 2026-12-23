# Kiểm toán tìm kiếm và ánh xạ đa vùng chọn

## Kiến trúc và đường cơ sở

- Mốc kiểm toán là workspace trên Git `6c9c316` và EXE Portable QA `20261222T100336Z-8zbg4uyg` của lần bàn giao trước. Mốc Git chưa chứa các tệp Template Studio đang phát triển. Bộ kiểm thử ban đầu đạt **132/132**.
- Create Mode và Edit Mode dùng chung hộp thoại, bản chụp tài liệu Word và bộ tạo placeholder. Tìm kiếm trả tọa độ đoạn và khoảng ký tự gốc. Ánh xạ kiểm tra cấu trúc Word, tạo một nhóm sửa có cùng nguồn và formatter, rồi chuẩn bị DOCX trong bộ nhớ. Lịch sử ghi nhóm sau khi kiểm tra cấu trúc, kiểm tra placeholder và đối chiếu tệp nguồn thành công.
- Khi lưu, cơ chế Template Studio hiện có công bố tài liệu và ghi cấu hình qua giao dịch lưu. Định danh trường tiếp tục dùng nguồn và tên trường, còn các lần xuất hiện dùng cùng biểu thức placeholder. Các ca ghi đều dùng DOCX và hồ sơ tổng hợp.

## Phát hiện và khắc phục

| Hiện tượng | Nguyên nhân gốc | Xử lý và bằng chứng |
| --- | --- | --- |
| **Bỏ chọn tất cả** hoặc bỏ checkbox cuối có thể đưa kết quả đang xem trở lại cấu hình. Con trỏ đặt thủ công có thể bị hiểu là yêu cầu dùng kết quả cũ. | Tập rỗng được dùng cho cả trạng thái lựa chọn tự động và trạng thái người dùng đã chủ động bỏ chọn. Chuyển động con trỏ không đổi vùng bôi đen chưa làm mất dấu điều hướng. | Ghi nhận lựa chọn tường minh và theo dõi cả chuyển động con trỏ. Ca hồi quy thử chọn tất cả hai lần, bỏ tất cả, bỏ checkbox cuối, đặt con trỏ thủ công, rồi quay lại ánh xạ kết quả đang xem bằng điều hướng. |
| Tìm kiếm có thể bỏ sót chữ hoa Unicode hoặc trả về tọa độ rỗng hay phạm vi rộng hơn phần thực sự khớp. | Bộ lọc chuẩn hóa cả đoạn, còn hàm định vị chuẩn hóa từng phần bằng quy tắc khác. Ký tự mở rộng khi chuẩn hóa có cùng tọa độ gốc ở nhiều vị trí. | Dùng cùng biểu diễn tìm kiếm cho từ khóa và cả đoạn rồi chỉ chấp nhận ranh giới Word hợp lệ. Ca hồi quy dùng tiếng Việt NFC và NFD, dấu kết hợp, emoji, sigma, Hangul, `ß`, tab, số và dấu câu. Ánh xạ thủ công báo rõ khi vùng chọn cắt giữa một cặp UTF‑16. |
| Điều hướng khi tác vụ nền đang chạy có thể hủy và khởi động lại chính lượt tìm kiếm đó. | Luồng nhập từ khóa và luồng điều hướng gửi tác vụ riêng. | Tái sử dụng tác vụ đang chạy, áp dụng số bước điều hướng đã yêu cầu, kiểm tra bản chụp và từ khóa trước khi nhận kết quả. Chỉ mục thuộc phiên tài liệu hiện hành. Tác vụ kiểm tra hủy ngay cả trong đoạn dài. Ca hồi quy mô phỏng kết quả cũ hoàn thành muộn, đổi tài liệu và đóng phiên. |
| Chọn tất cả dựng lại danh sách và việc điều hướng tính lại phạm vi đã chọn. | Cập nhật checkbox dùng cùng đường với dựng danh sách. Thông tin kết quả đang xem và tính hợp lệ bị cập nhật cùng lúc. | Cập nhật checkbox tại chỗ, giữ hàng đang xem, dùng lại số đếm và lý do đã tính. Vùng tô sáng dùng tọa độ UTF‑16 đã tính cho các đoạn đang hiển thị. |
| Một cụm nhiều vị trí trong cùng run mất thời gian ghi DOCX và cập nhật xem trước. | Mỗi vùng chép và ghi lại toàn văn bản của cùng nút `w:t`. Sau khi xác nhận, vùng xem trước có thể được cập nhật trước rồi dựng lại khi chuyển chế độ hiển thị. | Ghép các đoạn cắt theo tọa độ gốc và ghi mỗi nút văn bản một lần. Vẫn đối chiếu cả nhóm và kiểm tra DOCX đầu ra bằng bộ xuất. Cập nhật xem trước một lần, giữ đoạn đang xem và gộp các sửa đoạn vào một khối Qt. Ca hồi quy đếm lần ghi, so sánh XML và mô phỏng lỗi sau lần ghi đầu. |

## Phép đo

Chạy `python -B -X utf8 -m scripts.benchmark_search_mapping --rounds 9` trên Windows với Qt offscreen. Mỗi bộ gồm 80 đoạn nền và một đoạn có số vị trí ghi ở bảng. Các số là trung vị theo mili giây. Hai phiên dùng cùng bộ đo, cùng Python, PySide6 và bộ phụ thuộc. Mã trước tối ưu được nạp từ đúng ba module trong gói Portable QA đường cơ sở. Phép đo giao diện bao gồm thời gian chờ tác vụ Qt và bố trí lại vùng xem trước.

| Số vị trí | Tìm lần đầu trước → sau | Truy vấn kế tiếp trước → sau | Chuẩn bị DOCX trước → sau | Xác nhận qua UI trước → sau |
| ---: | ---: | ---: | ---: | ---: |
| 1 | 0,33 → 0,33 | 0,27 → 0,01 | 22,39 → 28,30 | 41,21 → 42,24 |
| 10 | 0,48 → 0,38 | 0,41 → 0,01 | 26,23 → 23,28 | 42,19 → 61,25 |
| 50 | 1,09 → 0,65 | 0,93 → 0,03 | 23,83 → 25,22 | 66,72 → 46,82 |
| 100 | 1,78 → 0,98 | 1,67 → 0,05 | 23,08 → 29,46 | 70,87 → 46,39 |
| 2.000 | 32,04 → 13,02 | 30,09 → 0,90 | 357,48 → 37,80 | 596,15 → 134,79 |

Ở 2.000 kết quả, thời gian mở danh sách giảm từ 61,43 xuống 15,91 ms, chọn tất cả từ 86,82 xuống 3,72 ms, điều hướng từ 7,97 xuống 0,45 ms và đổi checkbox từ 4,98 xuống 3,26 ms. UI xác nhận nhóm 10 vị trí mất thêm 19,06 ms trong phép đo này. Thời gian UI bao gồm nhịp thăm dò tác vụ Qt và thao tác hiển thị. Đo chuẩn bị DOCX riêng cho nhóm 10 vị trí giảm 2,94 ms.

## Nghiệm thu

| Trạng thái | Kịch bản và bằng chứng |
| --- | --- |
| **FAIL** tại baseline, **PASS** sau sửa | Tái hiện bỏ chọn rồi vẫn nhận kết quả cũ, không tìm thấy `ΟΣ`, và trả tọa độ rỗng hoặc sai toàn ký tự với truy vấn Hangul từng phần. Các ca hồi quy tương ứng đạt sau sửa. |
| **PASS** | Tìm 0/1/nhiều kết quả, dấu tiếng Việt, ký tự Unicode, số, dấu câu, tab, nhiều run, nhiều kết quả cùng đoạn, ô bảng, kết quả Trước/Tiếp và con trỏ xem trước. Ca tác vụ nền xác nhận kết quả đến muộn bị bỏ qua, điều hướng dùng lại tác vụ đang chạy, chỉ mục được giải phóng khi đổi nguồn hoặc đóng phiên. |
| **PASS** | Vùng chọn thủ công, kết quả đang xem, chọn tất cả, chọn 5/10, bỏ từng vị trí và bỏ tất cả. Nhóm thử nhiều nguồn và formatter cho cùng định danh ở mỗi lần xuất hiện. Tệp đã đổi, placeholder được bảo vệ, kết quả chồng lấn và phạm vi nguồn được kiểm tra trước khi ghi. |
| **PASS** | Hoàn tác và làm lại từng nhóm, loại lịch sử làm lại sau chỉnh sửa mới, và mô phỏng lỗi giữa quá trình ghi DOCX vào bản sao. Kiểm tra nội dung, dấu trạng thái bản nháp, dữ liệu cấu hình và khả năng phục hồi giao dịch lưu bằng các ca Template Studio hiện có. |
| **PASS** | Create Mode nhập tài liệu, nhận diện trường, ánh xạ thủ công và hàng loạt, kiểm tra, lưu, mở lại, điền và xuất Word. Edit Mode sử dụng lại trường đã có, đổi nguồn, giữ hoặc hủy cấu hình nháp, lưu bản mới và cập nhật tại chỗ qua bộ kiểm thử hiện có. |
| **PASS** | So sánh cấu trúc DOCX sau ghi. Run giữ font, cỡ, màu và thuộc tính ký tự. Các đoạn ngoài phạm vi, ảnh, header, footer, section, ngắt trang, ô gộp và nội dung ngoài lựa chọn được đối chiếu qua XML và các thành phần ZIP. |
| **PASS** | 137 kiểm thử hồi quy toàn hệ thống và smoke PySide6 ở 100%, 125%, 150%, 200% DPI. Bản Portable QA giải nén và chạy các phép thử EXE với kho Templates bên ngoài, kiểm tra hồ sơ và phục hồi giao dịch. |
| **PASS** | Điều khiển trực tiếp EXE Portable cuối qua Windows UI Automation trong Edit Mode. Mở DOCX từ kho ngoài, tìm 10 kết quả, chọn tất cả, ánh xạ, hoàn tác, làm lại, rồi lưu. Đọc DOCX sau lưu xác minh đủ 10 lần xuất hiện mới và một lần xuất hiện cũ. |
| **BLOCKED** | Đối chiếu bố cục kết xuất trực tiếp bằng Microsoft Word. Kích hoạt COM trong sandbox trả `0x80070520`. Lượt thử với quyền bổ sung khởi động tiến trình Word riêng nhưng không tạo PDF, nên đã dừng tiến trình thử nghiệm. Đã chuẩn bị hai DOCX tổng hợp để kiểm tra bố cục trên phiên Word tương tác. |
| **NOT TESTED** | NVDA, nhiều người chỉnh cùng lúc trên ổ mạng, và đối chiếu kết xuất giữa các phiên bản Word, bộ phông và máy in khác nhau. |

### Tệp thay đổi

- [template_studio_service.py](../../src/services/template_studio_service.py) chứa chỉ mục phiên tìm kiếm, gắn ranh giới Unicode với Word và xác thực theo nhóm.
- [template_studio_document.py](../../src/services/template_studio_document.py) gom các lát cắt và ghi văn bản theo nút Word.
- [template_studio.py](../../src/ui_pyside/template_studio.py) đồng bộ lựa chọn, tác vụ nền, kết quả đang xem và xem trước.
- [test_template_studio.py](../../tests/test_template_studio.py) thêm năm ca tự động về Unicode, hủy và cách ly tìm kiếm, chuyển vùng chọn, bảo toàn dữ liệu và lỗi ghi XML. Ca quy trình hiện có kiểm thêm hoàn tác hai nhóm và làm lại từng nhóm.
- [benchmark_search_mapping.py](../../scripts/benchmark_search_mapping.py) tạo DOCX tổng hợp, đo từ 1 đến 2.000 vị trí và hỗ trợ profiling.

### Tệp đối chiếu

[DOCX gốc](../../dist/QA-Portable-1.6.1-20261222T110852Z-h40levf6/Search-Mapping-Audit/goc.docx) · [DOCX đã ánh xạ](../../dist/QA-Portable-1.6.1-20261222T110852Z-h40levf6/Search-Mapping-Audit/anh-xa.docx) · [Mẫu đo trước](../../dist/QA-Portable-1.6.1-20261222T110852Z-h40levf6/Search-Mapping-Audit/baseline.json) · [Mẫu đo sau](../../dist/QA-Portable-1.6.1-20261222T110852Z-h40levf6/Search-Mapping-Audit/after.json) · [Kết quả runtime Portable](../../dist/QA-Portable-1.6.1-20261222T110852Z-h40levf6/RUNTIME_TESTS.json)

### Đối chiếu dữ liệu gốc

So với ảnh chụp đầu lượt, SHA-256 của cả 53 tệp trong `Templates` giữ nguyên. SHA-256 của `data.json` thay đổi trong khoảng kiểm toán. Chưa xác định được tiến trình đã ghi tệp và phiên bản hiện tại của tệp được giữ nguyên. Lượt nghiệm thu cuối chạy với workspace tổng hợp riêng. Đối chiếu trước và sau lượt này cho thấy cả 54 tệp gốc giữ nguyên SHA-256.

## Giới hạn và kiểm thử thủ công

- Tìm kiếm định vị theo từng đoạn Word, kể cả đoạn trong ô bảng. Chuỗi đi qua ranh giới đoạn cần được xử lý theo từng đoạn. Các vùng được bảo vệ như trường Word hay bookmark ngăn cách được hiển thị với lý do khi ánh xạ.
- Bộ so sánh XML xác minh các phần ngoài vùng sửa như ảnh, header, footer, section và thuộc tính ký tự. Kết quả bố cục in phụ thuộc vào ứng dụng Word và bộ phông trên máy đích.
- Hai DOCX đối chiếu có một trang chứa ba vị trí ánh xạ, một vị trí giữ nguyên và một trang riêng sau ngắt trang. Khi kiểm thử trực quan trong Word, đối chiếu màu, chữ đậm, chữ nghiêng, gạch chân, bảng và dòng giữ nguyên ở trang đầu, cùng toàn bộ trang sau ngắt.
- Các tổ hợp máy in, bộ phông khác máy kiểm thử, trình đọc màn hình và nhiều người chỉnh cùng một mẫu qua ổ mạng thuộc phạm vi kiểm thử thủ công riêng.

Phạm vi chức năng đã đạt có thể đưa vào thử nghiệm nội bộ bằng [Portable QA](../../dist/QA-Portable-1.6.1-20261222T110852Z-h40levf6/Word_Support_v1.6.1_Windows_x64_Portable.zip). Nghiệm thu bố cục in cần hoàn tất trên phiên Microsoft Word tương tác.
