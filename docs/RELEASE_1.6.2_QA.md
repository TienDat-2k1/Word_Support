# Word Support 1.6.2 Stable Release

## Phạm vi

Baseline gồm mã `b50cc02` và các bản sửa Multi-Record Merge đã có trong cây làm việc. Bộ unittest baseline đạt 144/144. Các lần kiểm tra dùng hồ sơ và tài liệu tổng hợp trong thư mục riêng. Các thay đổi đang có trong cây làm việc được giữ lại cho bản phát hành.

Ứng dụng tiếp tục dùng PySide6, PyInstaller onedir, python-docx và openpyxl. Kho JSON, cấu hình và biểu mẫu vẫn ở thư mục làm việc do người dùng quản lý. Mỗi lượt xuất dùng snapshot riêng cho từng hồ sơ. Template Studio dùng chung tọa độ đoạn, text run và ô bảng cho trường chung và các record.

## Vấn đề và thay đổi

| Phát hiện | Thay đổi | Tệp |
|---|---|---|
| Kiểm tra xung đột duyệt toàn bộ thẻ khi xác nhận từng vị trí | Tìm nhị phân thẻ có thể giao với vùng chọn. Kiểm thử ranh giới bao gồm con trỏ, thẻ sai cú pháp, thẻ sát nhau và nhiều dòng. | `src/services/template_studio_document.py`, `tests/test_template_studio.py` |
| Validator gặp lại cùng biểu thức ở nhiều vị trí Word | Đánh giá mỗi biểu thức một lần trong lượt kiểm tra. Báo đúng lần xuất hiện đầu tiên và tên trường đầy đủ nếu giá trị lỗi. | `src/services/template_validation_service.py`, `tests/test_multi_record.py` |
| Chẩn đoán trong EXE mới kiểm tra từng khâu riêng | Bổ sung ca xuyên suốt tạo, tìm kiếm, ánh xạ hàng loạt, Undo/Redo, sửa, lưu, chọn hai nguồn và xuất Word ngay trong EXE. | `src/diagnostics.py`, `scripts/check_portable.py` |
| Cần phương án nâng cấp khi kho và ứng dụng ở cùng thư mục | Build tạo ZIP cập nhật chỉ chứa ứng dụng, tài liệu và giấy phép. Bộ xác minh từ chối gói cập nhật chứa dữ liệu hoặc thư mục làm việc. | `scripts/package_release.py`, `scripts/verify_release.py`, `scripts/check_portable.py` |

Các bản sửa trước của Template Studio bao gồm dấu ngắt Word, phạm vi chọn tất cả theo nhóm, đổi nguồn, Undo/Redo, xuất thử trong Create Mode và Validation đối với giá trị mặc định. [Báo cáo QA Multi-Record Merge](multi-record-merge-qa.md)

## Đo hiệu năng

Số đo dưới đây là trung vị trên Windows 11 x64 build 26200 với CPython 3.15.2. Tải đặc trưng chứa 2.000 placeholder và 2.000 kết quả tìm kiếm trong một đoạn. Phép đo ghép cặp Validator thay phiên chạy hàm baseline và hàm mới trên cùng một báo cáo đã phân tích.

| Công đoạn | Baseline | 1.6.2 |
|---|---:|---:|
| Kiểm tra xung đột, 2.000 vị trí | 103,4 ms | 2,4 ms |
| Tìm kiếm đã lập chỉ mục, 2.000 vị trí | 0,7 ms | 0,8 ms |
| Mở và phân tích mẫu 2.000 thẻ | 47,8 ms | 49,2 ms |
| Kiểm tra trước khi xuất, 2.000 thẻ lặp | 1,8 ms | 0,7 ms |
| Kiểm tra Validator ghép cặp | 0,201 ms | 0,062 ms |
| CPU cho kiểm tra Validator ghép cặp | 0,188 ms | 0,062 ms |
| Điền và nén DOCX trong RAM, 400 thẻ | 23,42 ms | 23,78 ms |
| CPU cho điền và nén DOCX trong RAM | 23,44 ms | 23,44 ms |
| RAM đỉnh của tải đặc trưng | 202,1 MiB | 203,2 MiB |
| Khởi động tiến trình trong phép đo mã nguồn | 420,1 ms | 428,6 ms |
| Lọc 10.000 hồ sơ trong phép đo mã nguồn | 7,5 ms | 3,5 ms |
| Đọc JSON 10.000 hồ sơ | 142,3 ms | 102,6 ms |
| Tải danh mục 38 mẫu từ đầu | 939,8 ms | 937,8 ms |
| Đến cửa sổ chính của EXE Portable, ba lượt | 461 ms | 319 ms |
| Working set trung vị của EXE Portable | 94,3 MiB | 91,9 MiB |

Tải Studio riêng đối chiếu lại mẫu 12 record và 1.440 vị trí dùng ở lượt QA trước bản phát hành.

| Công đoạn | Baseline | 1.6.2 |
|---|---:|---:|
| Mở mẫu DOCX | 78,89 ms | 80,74 ms |
| Nhận diện trường | 33,97 ms | 33,43 ms |
| Tạo snapshot 12 hồ sơ | 0,04 ms | 0,04 ms |
| Tìm 720 vị trí | 12,85 ms | 13,17 ms |
| Ánh xạ và kiểm tra | 100,95 ms | 98,17 ms |
| Kết xuất xem trước | 13,02 ms | 10,96 ms |
| Lưu tài liệu đã chuẩn bị | 4,35 ms | 9,29 ms |
| Điền và xuất Word | 100,99 ms | 92,22 ms |

Các lượt benchmark tổng hợp có độ biến thiên I/O lớn, kể cả ở đường mã Excel giữ nguyên. Lượt xuất Word 38 mẫu độc lập đo 762,4 ms và 1.986,2 ms. Lượt đối chiếu Word xen kẽ trên 12 mẫu đo 484,1 ms và 541,7 ms. Các số này được giữ làm số liệu quan sát. Phép đo Word ghép cặp trong RAM cho thấy chi phí CPU ổn định. Lợi ích được xác nhận ở bước kiểm tra xung đột và kiểm tra biểu thức lặp.

Chạy lại tải đặc trưng bằng `python -m scripts.benchmark_performance --studio-dense`.

## Kiểm thử

| Hạng mục | Trạng thái | Kết quả |
|---|---|---|
| Create Mode và Edit Mode | PASS | Tạo, mở lại, sửa, lưu và xuất mẫu thường và mẫu nhiều record. |
| Search và ánh xạ đa vùng chọn | PASS | Ranh giới placeholder, nhóm record, lựa chọn xung đột, Undo/Redo và dữ liệu tìm kiếm lỗi thời. |
| Multi-Record Merge | PASS | Ánh xạ và xuất đúng thông tin chung, giá trị riêng từng record và Formatter. Kiểm thử tải 12 hồ sơ và cảnh báo đúng nguồn dữ liệu lỗi. |
| DOC qua Microsoft Word | PASS | Tạo DOC nhị phân, chuyển và chạy lại quy trình Create/Edit/Export. Đọc lại DOCX chỉnh bằng Word và nhận diện thêm placeholder namespaced. |
| Chất lượng Word | PASS | Đối chiếu từng byte của 20 thành phần DOCX và từng pixel của ba trang do Microsoft Word kết xuất. Kiểm tra giá trị, font, căn lề, bảng gộp, ảnh, header/footer và dấu ngắt. |
| Hồi quy toàn hệ thống | PASS | 146/146 unittest và smoke PySide6 ở DPI 100%, 125%, 150% và 200%. |
| Windows Portable từ ZIP | PASS | Mở và đóng cửa sổ Windows, chạy chẩn đoán hồ sơ, Studio, Word và Excel. Xác minh thư mục làm việc độc lập, đường dẫn tiếng Việt, kho mẫu ngoài EXE, di chuyển thư mục và đọc kho JSON cũ. Chẩn đoán từ thư mục bàn giao xác nhận Python và Qt đều được nạp từ `_internal` khi PATH chỉ chứa các thư mục Windows. |
| Gói cập nhật và khởi động lại | PASS | Giải nén EXE mới, mở hai lần với kho làm việc giả lập và kiểm tra lại hồ sơ, metadata, Validation, biểu mẫu và bản sao lưu. |
| Công cụ chạy kiểm thử ZIP cập nhật | FAIL → PASS | Lượt đầu dừng vì biến backup che khuất đường dẫn ZIP. Sửa tên biến và chạy lại toàn bộ build cùng bộ kiểm thử. |
| Máy sạch riêng và LibreOffice | NOT TESTED | Kiểm thử chạy trên Windows 11 x64. Bộ chạy EXE cô lập PATH khỏi công cụ phát triển. DOC được xác minh bằng Microsoft Word. |

## Cấu trúc và hướng dẫn

```text
Word_Support_v1.6.2/
├── Word_Support.exe
├── _internal/
├── Templates/
├── Output/
├── Backups/
├── Logs/
├── Licenses/
├── data.json
├── README.txt
├── CHANGELOG.md
├── VERSION
└── THIRD_PARTY_NOTICES.txt
```

ZIP Portable dùng để cài mới. ZIP Application Update dùng để giải nén cạnh phiên bản cũ rồi mở EXE mới với `--workspace` trỏ vào kho hiện có. DOCX và XLSX sử dụng thư viện đi kèm. Chuyển DOC cũ cần Microsoft Word hoặc LibreOffice. Gói mã nguồn Qt và tệp SHA-256 đi kèm từng ZIP. [Hướng dẫn sử dụng và nâng cấp](RELEASE_GUIDE.md)

### Tái tạo bản phát hành

Dùng CPython 3.15.2 x64, PyInstaller 6.22.3, Qt/PySide6 6.12.0, python-docx 1.2.0 và openpyxl 3.1.5. Quy trình dùng `requirements-build.txt` cùng các cache wheel và mã nguồn đã khóa phiên bản.

```powershell
.\.venv\Scripts\python.exe -B -X utf8 scripts\build_portable.py --wheelhouse dist/.portable-wheelhouse --source-cache dist/.portable-sources
```

Bản Portable 1.6.1 cũ còn ở thư mục phát hành riêng. EXE 1.6.2 dùng gói onedir và giữ thư mục `_internal` cạnh EXE. Tệp thực thi phát hành chưa được ký số.

## Tệp bàn giao

Thư mục bàn giao chứa bản Stable cùng báo cáo runtime, nhật ký build và tệp kiểm tra toàn vẹn của từng ZIP.

| Tệp | Kích thước |
|---|---:|
| [ZIP Windows x64 Portable](../dist/Word_Support_1.6.2_Stable/Word_Support_v1.6.2_Windows_x64_Portable.zip) | 34.838.484 byte |
| [ZIP cập nhật thành phần ứng dụng](../dist/Word_Support_1.6.2_Stable/Word_Support_v1.6.2_Windows_x64_Application_Update.zip) | 34.837.791 byte |
| [ZIP mã nguồn Qt](../dist/Word_Support_1.6.2_Stable/Word_Support_v1.6.2_Qt_Corresponding_Source.zip) | 73.623.168 byte |
| [Word_Support.exe](../dist/Word_Support_1.6.2_Stable/Word_Support_v1.6.2/Word_Support.exe) | 5.331.340 byte |
| Thư mục Portable đã giải nén | 77.912.635 byte |

Kiểm thử nguồn, DOC/DOCX và Windows Portable đạt yêu cầu cho bản bàn giao 1.6.2 trên Windows 11 x64. [Kết quả chạy EXE](../dist/Word_Support_1.6.2_Stable/RUNTIME_TESTS.json)
