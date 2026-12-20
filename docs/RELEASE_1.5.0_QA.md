# Nghiệm thu Word Support 1.5.0

Bản phát hành Windows x64 được dựng bằng PyInstaller onedir trên Windows 11 build 26200, CPython 3.15.2 và PySide6 6.12.0. Checkpoint `dist/checkpoint-truoc-1.5.0.zip` lưu mã nguồn đang làm việc trước đợt rà soát, gồm giao diện Fluent đã nâng cấp. Git HEAD của checkpoint là `f7f2a3707f7c553581a298b71d380c58ab3e0944`. Các phép thử dùng dữ liệu tổng hợp trong thư mục riêng.

## Rà soát và các sửa đổi

| Phạm vi | Phát hiện và xử lý |
| --- | --- |
| Qt Widgets, toolbar, menu và tác vụ nền | Selector QSS chung áp chiều cao 7 px của thanh tiến độ hồ sơ cho cả hộp thoại tác vụ. Khoanh selector theo objectName của thanh trên form. Smoke test xác nhận hộp thoại giữ chiều cao đầy đủ và nút hủy vẫn dừng tác vụ chuẩn bị. |
| Model/View hồ sơ | Lần lưu chỉ sửa nội dung vẫn chuẩn hóa lại mọi tên hồ sơ và reset model. Tái sử dụng khóa tìm kiếm đã chuẩn hóa và giữ model nếu tên, liên kết Excel và thứ tự không đổi. |
| Cây và danh sách biểu mẫu | Bỏ chọn một mục từng xóa và dựng lại cả danh sách. Cập nhật từng mục theo đường dẫn, giữ mục hiện tại nếu còn và khôi phục vị trí cuộn. Mỗi đường dẫn vẫn đại diện cho một mẫu riêng. |
| Đóng gói và nhận diện ứng dụng | EXE cũ dùng icon mặc định và cửa sổ chưa hiển thị phiên bản. Bổ sung icon Windows và Qt, dùng `VERSION` chung cho metadata EXE, thanh trạng thái, thư mục và ZIP. |
| Nghiệp vụ và kiến trúc | Đối chiếu kho JSON, cache theo phiên bản tệp, worker, luồng nhập/xuất, parser, formatter, biểu thức ngày, kiểm tra mẫu và Validation. Giữ cùng service và định dạng dữ liệu. Các điểm nạp động và tài nguyên Qt được giữ để bảo toàn runtime. Rà soát import bằng AST và đối chiếu điểm sử dụng trước khi quyết định giữ mã. |

Các thay đổi của đợt phát hành nằm ở `src/config.py`, `src/diagnostics.py`, `src/ui_pyside/window.py`, `src/ui_pyside/appearance.py`, `src/ui_pyside/record_model.py` và `src/ui_pyside/word_support.ico`. Quy trình build và kiểm thử cập nhật `Word_Support.spec`, `scripts/build_portable.py`, `scripts/check_portable.py` và `scripts/smoke_pyside.py`. Thông tin phát hành cập nhật `VERSION`, `README.md` và `CHANGELOG.md`. Giao diện Fluent từ đợt trước vẫn là một phần của lần phát hành này. [Báo cáo và ảnh giao diện](FLUENT_UI_QA.md)

## Nghiệm thu chức năng

| Nhóm | Kết quả |
| --- | --- |
| Đơn vị và tích hợp | 95 unittest đạt, gồm kho JSON, sao lưu, nhập/xuất Excel, Word, tác vụ, formatter và Validation. |
| Hồ sơ | Tạo, lưu, cập nhật, xóa, tìm, lọc, sắp xếp và chuyển hồ sơ. Hủy chuyển giữ bản nháp. EXE đọc kho cũ và lưu vào kho hiện tại, giữ nguyên tệp nguồn cũ. |
| Biểu mẫu | Cây nhiều cấp, trùng tên ở các nhóm khác nhau, chọn cha và chọn một phần, lọc, bộ mẫu, cấu hình bắt buộc, mẫu lỗi và bỏ qua tệp tạm `~$`. Thử tệp đang khóa và kiểm tra lại sau khi mở khóa. |
| Placeholder, formatter, Validation | Kiểm tra thẻ ngày và phép cộng trừ, chuỗi formatter văn bản, số, tiền, tuổi, thời gian, giá trị mặc định, 12 chữ số ASCII khi cấu hình CCCD và xung đột giữa nhiều mẫu. Tiến độ đếm trường chung một lần. Hộp thoại bắt buộc giữ cấu hình cũ khi hủy. |
| Word và Excel | Kiểm tra xuất đơn/lô, thẻ chia run, bảng, đầu/chân trang, tác vụ hủy, số 0 đầu, tiếng Việt, công thức dạng văn bản, Excel mẫu, cập nhật tệp đích và xuất toàn bộ hồ sơ. |
| Giao diện | Smoke test đạt ở 100%, 125%, 150%, 200%. Kiểm tra F6, Shift+F6, Ctrl+N, Ctrl+S, thay đổi kích thước, giao diện sáng/tối và cuộn tới nút ở bố cục hẹp. Mô phỏng 1366×768, 1920×1080 và 2560×1440 với Qt. |
| Portable | Kiểm tra ZIP và bảng kê tệp, chạy EXE, thử shortcut với thư mục làm việc khác, chuyển thư mục sang đường dẫn tiếng Việt, thử kho trống và kho riêng. Chẩn đoán EXE xác nhận đủ menu, icon, QSS, phiên bản, đọc ghi hồ sơ, DOCX, XLSX và Validation. PATH kiểm thử dùng thư mục hệ thống Windows. |

## Hiệu năng

Cùng máy Windows 11 và cùng dữ liệu tổng hợp. Các số dưới đây là trung vị. Hai đợt benchmark tổng hợp chạy độc lập. Số đo Word và Excel chịu biến động tải máy và I/O.

| Tác vụ | Trước rà soát | Bản 1.5.0 |
| --- | ---: | ---: |
| Khởi động, 10.000 hồ sơ | 568,1 ms | 530,0 ms |
| Đọc kho JSON 10.000 hồ sơ | 312,0 ms | 284,1 ms |
| Tìm trong 10.000 hồ sơ | 16,1 ms | 15,4 ms |
| Cập nhật Model, tên và liên kết giữ nguyên | 18,93 ms | 1,73 ms |
| Mở hồ sơ có 40 trường | 6,1 ms | 4,7 ms |
| Dựng form 40 trường | 55,6 ms | 49,4 ms |
| Chọn hoặc bỏ chọn 38 mẫu | 18,6 ms | 15,3 ms |
| Quét và kiểm tra 38 DOCX lạnh | 2.361,2 ms | 2.332,1 ms |
| Quét và kiểm tra 38 DOCX có cache | 68,9 ms | 65,1 ms |
| Kiểm tra trước khi xuất 38 DOCX | 68,6 ms | 66,3 ms |
| Cập nhật Validation khi sửa một trường | 1,3 ms | 1,3 ms |
| Xuất 38 Word | 3.530,7 ms | 3.809,6 ms |
| CPU khi xuất 38 Word | 3.203,1 ms | 3.625,0 ms |
| Xuất XLSX 10.000 hồ sơ | 19.313,1 ms | 3.269,0 ms |
| Working set đỉnh benchmark tổng hợp | 335,1 MiB | 336,5 MiB |

Riêng Model, `cProfile` chỉ ra thời gian tập trung ở `fold()`. Phép đo xen kẽ 30 lượt mỗi phiên bản cho kết quả 18,93 ms và 1,73 ms. Các số đo tổng hợp cho thấy xuất lô Word biến động giữa hai đợt. Đợt phát hành giữ nguyên mã các engine xuất Word và Excel.

## Bàn giao và nâng cấp

- Thư mục phát hành `dist/Portable-1.5.0-20261219T070444Z-m9i966oi`. ZIP `Word_Support_v1.5.0_Windows_x64_Portable.zip` có dung lượng 34.583.987 byte, kèm SHA-256, mã nguồn Qt tương ứng, nhật ký build và `RUNTIME_TESTS.json`.
- Kho mẫu nằm trong `Templates` cùng cấp với `Word_Support.exe`. Gói có hướng dẫn và JSON khởi tạo rỗng. Hồ sơ và cấu hình giữ theo kiến trúc Portable hiện có với `data.json` và `settings.ini`. Tài nguyên chỉ đọc nằm trong `_internal`.
- Sao lưu từ **Dữ liệu → Tạo bản sao lưu…**, giải nén bản mới vào thư mục riêng và sao chép `Templates`, `data.json` và `settings.ini` từ bản cũ. Nếu bản cũ chỉ có `du_lieu.json`, dùng hướng dẫn riêng cho kho legacy. Kiểm tra dữ liệu và xuất thử trước khi chuyển sang dùng bản mới. [Hướng dẫn nâng cấp, quay lui và khôi phục](RELEASE_GUIDE.md#sao-lưu-nâng-cấp-và-quay-lui)
- Chưa kiểm thử trên Windows sạch, USB hoặc ổ D/E vật lý và chưa thử Snap Layout trên màn hình vật lý. Kích thước 2560×1440 được mô phỏng bằng Qt offscreen. Môi trường từ chối khởi tạo Word qua COM với lỗi `0x80070520`. Kiểm tra sửa DOCX dùng tệp tổng hợp do python-docx tạo. Build dùng hoàn toàn cache cục bộ. Chưa thử ngắt mạng vật lý.
