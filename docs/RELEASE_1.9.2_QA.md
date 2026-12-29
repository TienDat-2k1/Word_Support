# Word Support 1.9.2

## A. Rà soát hệ thống

Baseline là cây làm việc 1.9.1 gồm các chỉnh sửa đang có trước đợt rà soát. Baseline đạt 181 unittest và smoke PySide6. Bản sao hồ sơ và cấu hình nằm trong `dist/audit-1.9.2-local/private`. Các phép thử ghi dùng kho giả lập riêng. Đối chiếu SHA-256 xác nhận `data.json` và 58 tệp biểu mẫu, cấu hình hiện hành giữ nguyên nội dung.

| Mức | Phát hiện và nguyên nhân | Kết quả |
| --- | --- | --- |
| P0 | Gói cài mới lấy trực tiếp danh mục từ thư mục làm việc. Nội dung và siêu dữ liệu Word có thể đi cùng bản phát hành. | Gói cài mới và gói mã nguồn dùng tài nguyên sạch trong `release_assets/Các trường.docx`, gồm 25 khai báo mặc định. Gói cập nhật dành cho kho có sẵn. |
| P1 | `Fields.docx` có ưu tiên cao hơn nguồn chuẩn trong kho có cả hai tên. | Ưu tiên `Các trường.docx`. Kho cũ chỉ có `Fields.docx` vẫn dùng được và các định danh cũ vẫn được phân giải. |
| P1 | Xuất một lô có mẫu nhiều hồ sơ có thể lấy lại đồng hồ ở mỗi nguồn. Điều này có thể làm lệch ngày, giờ khi xử lý qua nửa đêm. | Bộ phân giải theo hồ sơ dùng cùng thời điểm với cả lô. Kiểm thử qua ngày nhuận. |
| P1 | Bản sao lưu có thể lấy cấu hình qua đường dẫn trỏ ra ngoài kho. | Xác minh đường dẫn và loại tệp trước khi sao lưu. Kiểm thử xác nhận tình huống bị từ chối trước khi ZIP được công bố. |
| P2 | Một dòng chừa trống trong bảng khai báo danh mục có thể làm cả danh mục lỗi. | Bỏ qua dòng trống và tiếp tục báo lỗi cho khai báo thiếu tên hoặc có kiểu không hợp lệ. |
| P2 | Tính lại chênh lệch danh mục sau mỗi lần xem. Phân giải thư mục mẫu lặp lại khi kiểm tra lô có cache. | Tái sử dụng kết quả xem trước theo nguồn và snapshot Field Registry. Phân giải thư mục gốc một lần cho bước kiểm tra lô có cache. |
| P2 | Hai biểu mẫu trong kho hiện hành dùng thẻ thiếu dấu đóng. | Đã định vị trong lượt đọc kiểm tra. Các tệp nghiệp vụ được giữ nguyên. |

Lượt kiểm tra chỉ đọc mở được kho 34 hồ sơ, 2 vụ việc hoặc vụ án, 1 bộ mẫu, 2 bố cục và danh mục 25 trường. Danh mục hiện hành chỉ có tên cũ `Fields.docx` và đã đồng bộ. Trong 52 mẫu DOCX có 45 mẫu đạt, 5 mẫu có cảnh báo và 2 mẫu có lỗi. Kho còn 3 tệp DOC.

- `2. Bắt tạm giam/TG1A - Danh sách giao, nhận trại.docx` có một thẻ cần bổ sung dấu đóng ở bảng 1, hàng 3, cột 6, đoạn 1.
- `2. Bắt tạm giam/TG3- Phiếu khám sức khỏe.docx` có hai thẻ cần bổ sung dấu đóng ở đoạn 12.

## B. Clean Code và kiến trúc

- Field Registry tiếp tục giữ ID, alias, tên cũ và kiểu. Tài liệu Word là nguồn khai báo, còn JSON lưu định danh và cấu hình vận hành. Cache giữ một bản xem trước và hết hiệu lực khi phiên bản tài liệu hoặc snapshot registry đổi. Bộ theo dõi Qt chỉ theo dõi tệp danh mục đang dùng.
- Template Studio, bộ kiểm tra mẫu, Form Designer và bộ xuất Word tiếp tục dùng chung parser và cơ chế phân giải. Bộ phân giải chuyển sang nguồn theo vai trò bằng một phương thức dùng chung, giữ thời điểm của lô. Giao diện nhập và bản xem trước Designer dùng chung Form Renderer. Thứ tự danh mục dùng ánh xạ có thứ tự để giảm lượt tìm trong danh sách.
- Gộp import trùng trong Template Studio. Dùng chung tên chuẩn giữa màn hình cấu hình và bộ đọc danh mục. Các phụ thuộc chạy và đóng gói giữ phiên bản đã khóa.
- `compileall`, `tabnanny`, `pip check` và kiểm tra whitespace của diff đạt. Phân tích 63 mô-đun `src` không tìm thấy chu trình import ở cấp mô-đun. Rà soát tĩnh trong đợt này dùng công cụ Python có sẵn.

## C. Hiệu năng

Benchmark dùng CPython 3.15.2 trên cùng máy Windows, Qt offscreen, DOCX tổng hợp có 64 trường và hồ sơ tổng hợp có 16 giá trị. Ba quy mô lần lượt là 100/50, 1.000/200 và 10.000/1.000 hồ sơ/mẫu. Đo thời gian thực bằng `perf_counter`, CPU tiến trình bằng `process_time`, peak working set qua Win32 và điểm nóng preflight bằng `cProfile`.

| Tác vụ | Nhỏ trước → sau | Vừa trước → sau | Lớn trước → sau |
| --- | ---: | ---: | ---: |
| Khởi động tiến trình Qt (ms) | 321,1 → 395,0 | 399,9 → 400,3 | 667,0 → 838,3 |
| Đọc hồ sơ JSON (ms) | 0,5 → 0,6 | 9,1 → 4,4 | 77,9 → 60,1 |
| Tìm hồ sơ (ms) | 0,0 → 0,0 | 0,2 → 0,1 | 1,3 → 0,5 |
| Nạp Field Registry mới (ms) | 10,2 → 11,8 | 21,2 → 11,7 | 21,5 → 12,0 |
| Xem trước danh mục đã nạp (ms) | 0,3 → 0,0 | 0,9 → 0,0 | 0,9 → 0,0 |
| Quét thư mục mẫu (ms) | 6,1 → 7,1 | 63,6 → 25,6 | 388,9 → 137,9 |
| Kiểm tra mẫu, cache rỗng (ms) | 1.378,4 → 514,8 | 4.790,3 → 1.919,4 | 23.108,8 → 11.116,3 |
| Nạp danh sách mẫu đã kiểm tra (ms) | 18,4 → 6,6 | 79,8 → 25,0 | 378,4 → 123,6 |
| Kiểm tra dữ liệu trước khi xuất Word (ms) | 43,8 → 9,8 | 147,1 → 38,6 | 781,6 → 193,0 |
| Xuất lô Word (ms) | 2.452,4 → 1.060,3 | 9.194,5 → 4.052,0 | 20.346,9 → 21.437,7 |
| Dựng form lần đầu (ms) | 160,3 → 55,9 | 270,2 → 112,6 | 315,1 → 313,0 |
| Cập nhật form đã dựng (ms) | 26,5 → 11,8 | 73,3 → 35,2 | 169,5 → 183,6 |
| Mở Form Designer (ms) | 78,0 → 34,6 | 92,0 → 52,3 | 62,4 → 63,0 |
| Mở Template Studio (ms) | 34,8 → 18,6 | 18,7 → 27,1 | 34,5 → 38,9 |
| Xuất Excel (ms) | 90,2 → 43,2 | 761,2 → 297,1 | 2.356,1 → 3.283,9 |
| Xây dựng bản xem trước Excel, tối đa 5.000 dòng/lượt (ms) | 68,8 → 27,3 | 842,4 → 263,7 | 1.527,5 → 2.343,1 |
| Nhập Excel và ghi cập nhật hồ sơ (ms) | 16,2 → 20,0 | 51,3 → 72,8 | 522,1 → 510,8 |
| Peak working set (MiB) | 250,1 → 250,0 | 270,9 → 271,6 | 412,5 → 409,2 |

Các dòng thời gian là trung vị và được làm tròn đến 0,1 ms. Giá trị 0,0 ms nằm dưới mức hiển thị này. Hai đợt đo tổng hợp có biến thiên theo tải hệ thống và bộ nhớ đệm của Windows. Quy mô lớn ghi nhận một số tác vụ chậm hơn, gồm khởi động, xuất Word và Excel. Ở quy mô này, CPU trung vị cho kiểm tra dữ liệu trước khi xuất Word là 750,0 → 187,5 ms và cho ghi lô Word là 18.046,9 → 20.046,9 ms.

Phép đo xen kẽ hai phiên bản trên cùng 200 mẫu đã nạp và cùng dữ liệu cho thấy trung vị kiểm tra trước khi xuất giảm từ **74,77 xuống 60,82 ms** (18,7%). `cProfile` với 1.000 mẫu xác nhận số lần gọi `Path.resolve` giảm từ 2.000 xuống 1.001. Bước kiểm tra đường dẫn từng mẫu vẫn chạy.

Phép đo xen kẽ riêng trên 10.000 hồ sơ cho kết quả khởi động 526,01 → 521,66 ms, xuất Excel 2.409,26 → 2.333,13 ms và dựng bản xem trước nhập Excel 1.414,42 → 1.432,11 ms. [Số liệu khởi động và Excel](../dist/audit-1.9.2-local/startup-xlsx-pair.txt)

Phép đo nhập có ghi dùng tệp ba cột. Lượt 10.000 hồ sơ được chia thành hai tệp 5.000 dòng theo giới hạn hiện hành. Cả hai bản mở lại kho đủ số dòng, ghi đúng giá trị cập nhật và giữ số 0 đầu của CCCD. [Số liệu nhập và ghi cập nhật](../dist/audit-1.9.2-local/import-commit-pair.txt)

Sau 41 vòng mở và đóng cả Form Designer lẫn Template Studio, working set tăng 2,7 MiB ở mỗi phiên bản (87,2 → 89,9 MiB và 87,4 → 90,1 MiB). Đây là số đo ngắn hạn trên một tiến trình cho mỗi phiên bản.

[Nhỏ 1.9.1](../dist/audit-1.9.2-local/bench-before-small.txt) · [Nhỏ 1.9.2](../dist/audit-1.9.2-local/bench-after-small.txt) · [Vừa 1.9.1](../dist/audit-1.9.2-local/bench-before-medium.txt) · [Vừa 1.9.2](../dist/audit-1.9.2-local/bench-after-medium.txt) · [Lớn 1.9.1](../dist/audit-1.9.2-local/bench-before-large.txt) · [Lớn 1.9.2](../dist/audit-1.9.2-local/bench-after-large.txt) · [Phép đo xen kẽ trước khi xuất](../dist/audit-1.9.2-local/preflight-pair.txt)

## D. Kiểm thử

Bản cuối đạt **184/184 unittest**, 0 lỗi, 0 bỏ qua. Smoke PySide6 đạt ở 100%, 125%, 150% và 200% DPI. Lần build đầu tiên phát hiện hồi quy ở bộ kiểm thử đồng hồ. Đã sửa việc chia sẻ thời điểm ở bộ phân giải và chạy lại toàn bộ suite.

| Luồng | Xác minh |
| --- | --- |
| Field Registry | Đọc cả hai tên DOCX theo thứ tự ưu tiên, bỏ qua dòng bảng trống, thêm và bỏ trường, đổi tên giữ ID, alias trùng, đồng bộ sau khi đổi tệp, lỗi tệp khóa/hỏng/thiếu và cấu hình cũ. |
| Template Studio | Tạo và sửa mẫu, phân tích và chèn thẻ, ánh xạ theo record, kiểm tra, lưu và xuất thử. Kiểm tra cả khôi phục giao dịch lưu bị gián đoạn. |
| Hồ sơ và vụ việc | Tạo, tìm kiếm, lọc, lưu và mở lại. Kiểm tra mã hồ sơ, vai trò người liên quan, xung đột ghi và liên kết Excel. |
| Form Designer | Chọn từng trường hoặc theo nhóm, tìm, kéo thả, thuộc tính, hoàn tác/làm lại, xem trước, lưu và áp dụng vào form nhập liệu. |
| Multi-Record Merge | Phân giải riêng từng nguồn, trường bắt buộc, formatter, ngày nhuận và lô xuất qua mốc nửa đêm. |
| Excel/CSV | Nhập và ghép cột, đối chiếu theo mã, cập nhật tệp Excel, xuất toàn bộ và giữ số 0 đầu. |
| Sao lưu và phục hồi | Phục hồi kho, biểu mẫu, Field Registry, Form Designer và vai trò trong vụ vào thư mục mới. Kiểm tra lỗi toàn vẹn và đích đang tồn tại. |
| Tương thích ngược | Kho JSON cũ, danh mục Fields, trường lịch sử, cấu hình và mẫu nhiều hồ sơ. Một ca đối chiếu 1.9.1 và 1.9.2 khớp byte cả 19 phần bên trong DOCX, gồm nội dung, kiểu, bảng, đầu và chân trang. |

## E. Phát hành và quay lui

**Windows x64 Portable 1.9.2** dùng PyInstaller 6.22.3 OneDir và CPython 3.15.2. Kết quả ở `dist/Portable-1.9.2-20261229T024527Z-1ab23tu2`.

| Tệp | Dung lượng |
| --- | ---: |
| `Word_Support_v1.9.2_Windows_x64_Portable.zip` | 35.100.369 byte |
| `Word_Support_v1.9.2_Windows_x64_Application_Update.zip` | 35.066.153 byte |
| `Word_Support_v1.9.2_Qt_Corresponding_Source.zip` | 73.623.168 byte |
| Thư mục `Word_Support_v1.9.2` đã giải nén | 78.180.945 byte |
| `Word_Support.exe` | 5.558.418 byte |

Build dùng wheelhouse và kho mã nguồn thư viện cục bộ. Bộ kiểm tra chạy EXE thực tế sau giải nén trên Windows build 26200. Các ca đạt gồm khởi động, shortcut, icon native, tạo và mở lại hồ sơ, cập nhật danh mục, danh mục bị khóa, Form Designer, Template Studio, xuất Word nhiều hồ sơ, Excel, sao lưu, phục hồi, kho cũ và gói cập nhật. Bộ kiểm tra di chuyển thư mục Portable và chạy từ đường dẫn khởi chạy riêng có dấu và khoảng trắng. Gói cập nhật giữ nguyên byte của hồ sơ, mẫu, danh mục, bố cục và bản sao lưu kiểm thử.

Trung vị thời gian đến cửa sổ native là **0,457 giây** qua ba lần chạy, với working set trung vị **102,4 MiB**. Có tệp SHA-256 cho từng ZIP. [Kết quả EXE](../dist/Portable-1.9.2-20261229T024527Z-1ab23tu2/RUNTIME_TESTS.json) · [Nhật ký build](../dist/Portable-1.9.2-20261229T024527Z-1ab23tu2/BUILD_LOG.txt)

EXE chạy với PATH chỉ gồm thư mục Windows và dùng runtime Python trong gói. Chưa thử trên máy Windows sạch thứ hai, Windows 10 hoặc máy đã tắt kết nối mạng ở cấp hệ điều hành. Kiểm thử tự động luồng DOC kế thừa đạt với bộ chuyển đổi mô phỏng. Ca chuyển DOC thật chưa chạy được vì Word COM trả về `0x80070520` khi khởi tạo trong phiên này và máy thiếu LibreOffice.

Sao lưu từ **Dữ liệu → Tạo bản sao lưu…** rồi đóng bản cũ. Giải nén ZIP cập nhật vào thư mục riêng và chạy `Word_Support.exe --workspace 'D:\Kho Word Support'` với đường dẫn thực tế. Giữ EXE cũ và bản sao kho trước nâng cấp. Khi cần quay lui, đóng bản mới, sao lưu mọi dữ liệu mới phát sinh và mở bản cũ với một bản sao của kho trước nâng cấp. [Hướng dẫn Portable](RELEASE_GUIDE.md)
