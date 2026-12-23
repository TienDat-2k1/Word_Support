# Kiểm toán và ổn định Template Studio Edit Mode

## Phạm vi và đường cơ sở

Mốc Git `6c9c316` có Template Manager, kiểm tra biểu mẫu và bộ xuất Word. Template Studio đang nằm trong các thay đổi sẵn có của workspace. Đường cơ sở chạy kiểm thử là toàn bộ workspace tại thời điểm bắt đầu đợt kiểm toán. Các ca dùng tài liệu và hồ sơ tổng hợp trong thư mục riêng. Đối chiếu SHA-256 trước và sau cho `data.json` cùng toàn bộ tệp trong `Templates` cho kết quả giống nhau.

Đã rà soát lối vào từ thư viện và Chi tiết kiểm tra, vòng đời hộp thoại, trạng thái Create/Edit, phạm vi nhận diện, ánh xạ và formatter, lưu cấu hình, ghi phần XML Word, kiểm tra cú pháp, xem trước, các đường xuất Word và nhập/xuất/sao lưu dữ liệu. Create và Edit dùng chung cửa sổ, bộ phát hiện trường, trình phân tích placeholder và bộ ghi DOCX. Edit có bản nháp riêng và dùng đường dẫn tương đối làm ID. Công việc đọc, kiểm tra và lưu chạy qua worker của ứng dụng.

Baseline có **125/125** ca đạt trong 49,6 giây. Smoke PySide6 đạt ở DPI mặc định. Các thông báo về tệp hỏng, khóa ghi và xung đột trong log xuất phát từ những ca chủ động gây lỗi. Phép thử bổ sung dừng hẳn tiến trình sau khi thay DOCX tái hiện lỗi **FAIL** của baseline.

## Lỗi, nguyên nhân và xử lý

| Mức | Hiện tượng và nguyên nhân | Khắc phục và ca hồi quy |
| --- | --- | --- |
| P0 | Dừng tiến trình giữa hai lần ghi để lại DOCX mới đi kèm cấu hình cũ. Nhánh hoàn tác chỉ chạy khi lời gọi lưu trả về ngoại lệ. | Ghi nhật ký ý định trước khi công bố DOCX, dùng bản sao lưu hiện có và kiểm tra hai trạng thái trước khi nạp thư viện. Dừng tiến trình thực bằng `os._exit` trước và sau khi ghi JSON, với cập nhật tại chỗ và lưu bản mới. Thử thêm xung đột khi Word đã sửa tệp sau gián đoạn. |
| P1 | **Lưu bản mới** luôn cho phép dùng bản chụp cũ. Nguồn thay đổi sau hộp thoại chọn tên có thể bị bỏ qua. | Chỉ cho phép dùng bản chụp đã cũ sau xác nhận rõ ràng. Ca hồi quy thay DOCX giữa bước đối chiếu và bước công bố bản mới. |
| P1 | Tìm kiếm hoặc đổi dòng tải lại bộ điều khiển ánh xạ. Formatter nháp biến mất và cửa sổ có thể đóng mà không hỏi. | Giữ giá trị nháp theo trường hoặc lần xuất hiện, khôi phục khi quay lại và yêu cầu xử lý trước khi lưu. Ca hồi quy lọc, thử đóng, quay lại và xác nhận ánh xạ. |
| P1 | Sau khi thay nguồn, lệnh mở bản làm việc Word có thể lấy lại bản tạm của nguồn trước. | Cảnh báo trong bước xác nhận thay nguồn. Sau khi người dùng đồng ý, bản làm việc mới lấy nội dung từ nguồn hiện hành. Ca hồi quy kiểm tra cả hủy đổi nguồn lẫn đồng ý đổi nguồn. |
| P2 | Hủy tác vụ đọc có thể chuyển sang chế độ phục hồi dành cho DOCX hỏng khi mẫu có lịch sử. | Phân biệt hủy tác vụ với lỗi đọc. Ca hồi quy hủy trước khi nạp và kiểm tra cửa sổ chưa có tài liệu. |
| P2 | Một lời gọi lưu lồng nhau có thể chạy tiếp trong lúc phiên trước đang hỏi xác nhận. | Chặn lưu lặp trong cùng hộp thoại và giữ khóa ghi cấp tệp. Ca hồi quy gọi lưu lần hai trong bước xác nhận. |
| P2 | DOCX trung gian đặt dưới một thư mục thuộc thư viện có thể xuất hiện khi quét. | Dùng tệp `.tmp` cùng thư mục đích để thay thế nguyên tử. Ca gián đoạn kiểm tra danh sách thư viện ngay sau khi ghi ý định. |
| P2 | Tổng chiều rộng tối thiểu của thanh lệnh Edit là 1.330 px logic ở phép đo offscreen, vượt 960 px logic của màn hình Full HD ở DPI 200%. | Tách hàng trạng thái, rút gọn nhãn và chuyển Quy tắc ánh xạ vào menu ánh xạ trong Edit. Phép đo sau khi nạp mẫu là 827 px logic. Kiểm thử đặt ngưỡng 960 px. |

Nhật ký nằm cạnh kho dữ liệu và chỉ tồn tại trong lúc giao dịch đang chờ. ZIP phiên bản và cấu trúc DOCX/JSON hiện có tiếp tục dùng được. Khi trạng thái trên đĩa đã bị thay bằng một phiên bản khác, ứng dụng dừng ở bước phục hồi và giữ lại tệp cùng nhật ký để đối chiếu.

## Kết quả kiểm thử

| Phạm vi | Trạng thái | Bằng chứng |
| --- | --- | --- |
| Baseline hiện có | PASS | 125 ca unittest và smoke PySide6. |
| Baseline, dừng tiến trình giữa DOCX và JSON | FAIL | Tiến trình thoát với mã 31. DOCX đã chứa placeholder mới trước khi callback ghi cấu hình chạy. |
| Bản sau sửa | PASS | 129/129 ca trong 33,0 giây từ môi trường build riêng. Smoke PySide6 đạt ở DPI 100%, 125%, 150% và 200%. |
| Mở/Edit theo ID, mẫu trùng tên ở hai nhóm, nạp lại metadata và cập nhật danh sách | PASS | Kiểm thử Qt qua Chi tiết kiểm tra và bộ fixture thay nguồn/lưu/khôi phục. |
| Trường, formatter, tên hiển thị, mặc định, bắt buộc, trùng lặp, chưa ánh xạ | PASS | Ca parser, Qt và kiểm tra trường; kiểm tra ghi lại cấu hình bằng Store mới. Hai placeholder cùng trường được phép xuất hiện ở các vị trí khác nhau. |
| Thay nguồn, tệp lỗi hoặc thiếu, khóa Windows, định dạng đầu vào | PASS | Ca DOCX/DOTX, giả lập DOC/RTF/DOCM, tệp sai đuôi và khóa chia sẻ Windows thực. |
| Lưu không đổi, hủy nháp, lưu bản mới, lỗi quyền ghi/cấu hình, xung đột | PASS | So sánh byte DOCX, cấu hình và tệp đích sau ca lỗi. |
| Gián đoạn tiến trình và khởi động lại | PASS | Bốn kịch bản tiến trình độc lập, gồm hoàn tác, giữ giao dịch đã ghi, dọn bản mới ghi dở và giữ tệp sửa ngoài. |
| Create Mode → Edit Mode và điền/xuất Word | PASS | Kiểm thử Qt và chẩn đoán chạy hai cửa sổ liên tiếp trên cùng fixture. |
| Hồi quy Word Support | PASS | Kiểm thử quản lý hồ sơ và mẫu, tìm kiếm, bộ mẫu, nhập CSV/Excel, xuất Excel, sao lưu và xuất Word nhiều hồ sơ. |
| Chất lượng DOCX mức cấu trúc | PASS | So sánh XML chính sau khi thay riêng chữ mục tiêu. So sánh byte các phần ZIP ngoài XML cần sửa. Kiểm tra font, cỡ chữ, căn/lề, khoảng cách, bảng, ô gộp, ảnh và quan hệ, header/footer, trường PAGE, ngắt trang và section. |
| UI tự động | PASS | Bộ lọc và cảnh báo nháp, khóa lưu lặp, cập nhật thư viện, đo chiều rộng Edit và thao tác trên hộp thoại Qt. |
| Bản Portable Windows x64 | PASS | Khởi chạy EXE và shortcut. Chạy Create/Edit và xuất thử bằng chẩn đoán trên EXE. Khôi phục qua lần mở EXE với workspace ngoài và đường dẫn tiếng Việt. |
| Phân trang trực quan và chuyển DOC thực bằng Word | BLOCKED | Phiên Windows trả `0x80070520` khi khởi tạo Word COM. |
| Kiểm tra bàn phím/chuột trên desktop với nhiều máy in và DPI hỗn hợp | NOT TESTED | Smoke Qt bao phủ các mức scale cố định và luồng lập trình. Kiểm tra thủ công còn trong danh sách nghiệm thu. |
| Mất điện, hỏng đồng thời ổ lưu trữ và bản sao lưu | NOT TESTED | Ca gián đoạn sử dụng dừng tiến trình sau khi nhật ký đã được ghi. |

## Hiệu năng

Windows x64, CPython 3.15, Qt offscreen, DOCX tổng hợp 2.000 đoạn và 120 tên trường, 15 lượt/luồng. Báo cáo thời gian tính bằng ms. Peak working set đo trên toàn tiến trình. Baseline chạy trong phiên có tải nền cao hơn, thể hiện qua chênh lệch CPU ở cả đường phân tích Word vốn ít thay đổi. Dùng số liệu để phát hiện dấu hiệu suy giảm trong fixture này.

| Luồng | Baseline trung vị / p95 | Sau sửa trung vị / p95 | CPU trung vị trước / sau |
| --- | ---: | ---: | ---: |
| Tạo cửa sổ Create | 9,7 / 11,6 | 9,4 / 12,4 | 15,6 / 15,6 |
| Mở Edit và nạp DOCX | 790,0 / 1.215,1 | 168,7 / 215,5 | 828,1 / 156,2 |
| Đọc và phân tích DOCX | 623,8 / 1.146,2 | 107,8 / 136,3 | 609,4 / 109,4 |
| Nhận diện trường | 200,1 / 467,8 | 31,6 / 75,3 | 187,5 / 31,2 |
| Cập nhật xem trước | 116,9 / 309,6 | 11,7 / 26,7 | 109,4 / 15,6 |
| Ghi bản sao DOCX đã chuẩn bị | 8,9 / 25,8 | 2,1 / 10,2 | 15,6 / 0,0 |
| Điền và xuất thử Word | 446,8 / 541,8 | 71,0 / 91,7 | 437,5 / 62,5 |

Peak working set là 289,4 MiB trước sửa và 292,1 MiB sau sửa. Các phép đo có mở và giải phóng 15 cửa sổ Create và 15 cửa sổ Edit. Chạy lại bằng `python -m scripts.benchmark_template_studio`.

## Gói QA và kết luận

Bản QA Portable 1.6.1 Windows x64 mở cửa sổ với trung vị 0,459 giây qua ba lượt. Working set trung vị khi khởi chạy là 94,8 MiB. Một lượt đầu mất 2,253 giây. Chẩn đoán chạy từ EXE đã giải nén, với PATH Windows và workspace độc lập. Phép thử phục hồi từ EXE so sánh lại từng byte của DOCX và JSON.

- [Gói QA Portable](../../dist/QA-Portable-1.6.1-20261222T090758Z-4oxmak1m/Word_Support_v1.6.1_Windows_x64_Portable.zip)
- [Kết quả runtime](../../dist/QA-Portable-1.6.1-20261222T090758Z-4oxmak1m/RUNTIME_TESTS.json)
- [Log build và kiểm thử](../../dist/QA-Portable-1.6.1-20261222T090758Z-4oxmak1m/BUILD_LOG.txt)

Các lỗi P0/P1 tái hiện được trong đợt kiểm toán đã có bản sửa và ca hồi quy đạt. Gói sẵn sàng cho QA nội bộ. Nghiệm thu sử dụng chính thức còn bước Word Desktop trên phiên có quyền mở Word, gồm chuyển DOC thực, đối chiếu dàn trang và kiểm tra tương tác bằng bàn phím/chuột.

## Thay đổi mã và giới hạn

- [template_studio.py](../../src/ui_pyside/template_studio.py), [window.py](../../src/ui_pyside/window.py) xử lý bản nháp, xác nhận lưu, bố cục và khôi phục lúc khởi động.
- [template_studio_service.py](../../src/services/template_studio_service.py), [template_studio_transaction.py](../../src/services/template_studio_transaction.py) xử lý tệp trung gian, nhật ký và khôi phục nhất quán.
- [diagnostics.py](../../src/diagnostics.py), [check_portable.py](../../scripts/check_portable.py) kiểm tra Create/Edit, xuất Word và phục hồi từ gói Windows thực.
- [test_template_studio_audit.py](../../tests/test_template_studio_audit.py), [benchmark_template_studio.py](../../scripts/benchmark_template_studio.py) chứa ca hồi quy và phép đo có thể chạy lại.
- Xem trước trong Studio trình bày văn bản trích xuất. Các cấu trúc Word đặc biệt đang được bảo vệ cần sửa trong Word. Xác nhận dàn trang thực tế vẫn cần phiên Microsoft Word tương tác.
