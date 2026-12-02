# Báo cáo kiểm thử Word Support Portable

## Phạm vi và môi trường

- Phiên bản trong `VERSION` là **1.3.0**. Bản Portable dùng tên gói riêng và được dựng từ mã nguồn hiện tại.
- Máy kiểm thử chạy Windows 11 x64 25H2, build 26200, với CPython 3.15.2 x64. Phụ thuộc giao diện là PySide6 Essentials/Shiboken6 6.12.0. DOCX dùng python-docx 1.2.0 và lxml 6.2.0. XLSX dùng openpyxl 3.1.5, et-xmlfile và defusedxml. typing-extensions là phụ thuộc runtime.
- Dùng PyInstaller 6.22.3 chế độ `onedir` để đặt CPython, DLL Qt và plugin ở `_internal`, đồng thời cho phép sao chép toàn bộ ứng dụng dưới dạng một thư mục. Thiết lập GUI Windows không có console. Kho không có icon ứng dụng riêng. Gói bỏ bộ render OpenGL phần mềm và tệp dịch Qt chưa được ứng dụng sử dụng.
- Kho dữ liệu thực được kiểm tra bằng trình đọc và xác thực JSON của ứng dụng. Các ca thử sửa/xóa dùng hồ sơ và mẫu tổng hợp trong thư mục tạm. Kho `Templates` phát hành chỉ có hướng dẫn, vì kho nghiệp vụ hiện tại chưa có danh sách mẫu được phép phân phối.

## Kiểm tra mã nguồn

| Hạng mục | Kết quả | Bằng chứng |
| --- | --- | --- |
| Kiểm tra phụ thuộc đã khóa phiên bản | PASSED | `pip check` |
| Toàn bộ unittest | PASSED | 65 ca kiểm thử gồm xuất Word theo lô, kiểm tra định dạng, Excel/CSV, lưu khóa/ghi nguyên tử, sao lưu/khôi phục, kho JSON cũ và gói nguồn. |
| Smoke PySide6 | PASSED | Các tỷ lệ 100%, 125%, 150% dùng Qt offscreen. Có mở hồ sơ cũ, nhập CSV/XLSX, đổi tên và chuyển nhóm mẫu, xác nhận xóa có thể phục hồi, sửa bộ mẫu và xuất Word. |
| Benchmark mã nguồn với dữ liệu tổng hợp | PASSED | 20 lần đo. Đọc 38 mẫu có trung vị 1,12 giây khi chưa có cache và 36 ms khi đã có cache. Xuất 38 DOCX có trung vị 1,95 giây. |

## Kiểm tra từ ZIP bàn giao

| Hạng mục | Kết quả | Bằng chứng |
| --- | --- | --- |
| Build, cấu trúc ZIP và Windows PE | PASSED | Kiểm tra SHA-256, CRC, EXE GUI x64, ProductVersion 1.3.0, DLL Python và plugin Windows của Qt. Kho mẫu nằm cạnh EXE, JSON khởi tạo là `{}`. |
| Chạy trực tiếp, shortcut và thư mục làm việc khác | PASSED | Mở và đóng cửa sổ Windows gốc. Chạy từ `.lnk` với thư mục làm việc riêng. Ở lần chạy trực tiếp, PATH chỉ chứa thư mục hệ thống. |
| Di chuyển thư mục và đường dẫn có dấu | PASSED | Đã chạy sau khi di chuyển cả bộ sang tên thư mục mới có khoảng trắng và dấu tiếng Việt. Thư mục làm việc khác cũng có dấu. |
| Kho mẫu bên ngoài | PASSED | Tự tạo lại `Templates` sau khi đổi tên thư mục. Đọc tệp mới và tệp sửa, nhận mẫu trong một thư mục con, cập nhật sau khi đổi tên hoặc xóa trên đĩa. Bỏ qua `~$` và nhận diện mẫu hỏng hoặc bị Windows khóa đọc. |
| Làm mới và xuất DOCX trong giao diện EXE | PASSED | Thêm hai mẫu trong lúc ứng dụng mở, làm mới qua menu, lưu hồ sơ, chọn thư mục xuất và xuất lô hai tài liệu. Kiểm tra nội dung, định dạng chữ nghiêng, byte của hai mẫu gốc và mở lại hồ sơ đã lưu. |
| JSON, khóa ghi, sao lưu và khôi phục | PASSED | Chẩn đoán EXE đọc kho trống khi tệp chưa tồn tại, giữ nguyên JSON hỏng, không ghi được qua khóa đang giữ, và sao lưu/khôi phục hồ sơ tổng hợp. Sao lưu cả mẫu và cấu hình được kiểm tra thêm ở bộ test mã nguồn. |
| Thư mục bị từ chối ghi và nhật ký | PASSED | Áp ACL từ chối ghi trên `Templates` của bản sao tạm. EXE báo lỗi quyền và giữ nguyên JSON. Chạy với `--verbose` tạo nhật ký cạnh ứng dụng, chỉ ghi loại lỗi của ca khóa tổng hợp. |
| XLSX | PASSED | EXE ghi bảng mẫu và đọc lại giá trị văn bản có số 0 đầu. Nhập CSV, ghép cột và xuất cập nhật liên kết Excel được kiểm tra trong bộ mã nguồn. |
| Nâng cấp từ 1.2.0 | PASSED | Dùng Store từ ZIP mã nguồn 1.2.0 đã xác minh để tạo hồ sơ tổng hợp. Chuyển bản sao dữ liệu, mẫu, tài liệu đầu ra và bản sao lưu sang Portable 1.3.0. EXE mở đúng hồ sơ và mẫu. Đối chiếu byte trên cả thư mục cũ và mới. |
| Windows 10 và Windows sạch chưa cài Python | NOT TESTED | Máy kiểm thử là Windows 11 có Python phát triển. Đã chạy EXE với PATH chỉ chứa thư mục hệ thống. |
| Mở/sửa trực tiếp bằng Word, chuyển DOC bằng Office hoặc LibreOffice | NOT TESTED | Ca sửa mẫu dùng python-docx. Bộ test mã nguồn mô phỏng kết quả của bộ chuyển đổi. |
| Xuất PDF | NOT TESTED | Ngoài phạm vi tính năng hiện có của Word Support. |

`FAILED` không xuất hiện trong lần build bàn giao. EXE có trạng thái Authenticode `NotSigned` và có thể hiện cảnh báo SmartScreen.

Các phép đo trên máy kiểm thử ghi nhận **2,47 giây** đến cửa sổ chính và **86,27 MiB** working set khi mở kho trống. Đây là một lần lấy mẫu. Bản Portable có **84.169.208 byte** (80,27 MiB). EXE có **5.082.538 byte** và ZIP phát hành có **37.238.444 byte** (35,51 MiB). Gói mã nguồn Qt đi kèm có **73.623.168 byte**.

Kết quả tự động và bằng chứng kiểm thử bổ sung nằm trong thư mục `dist/Portable-1.3.0-20261130T073911Z-jefy11tm`. Tham khảo [RUNTIME_TESTS.json](../dist/Portable-1.3.0-20261130T073911Z-jefy11tm/RUNTIME_TESTS.json), [BUILD_LOG.txt](../dist/Portable-1.3.0-20261130T073911Z-jefy11tm/BUILD_LOG.txt) và [GUI_QA.txt](../dist/Portable-1.3.0-20261130T073911Z-jefy11tm/GUI_QA.txt).

## Cấu trúc bản Portable

```text
Word_Support_v1.3.0/
├── Word_Support.exe
├── _internal/
├── Templates/
│   └── README.txt
├── Output/
├── Backups/
├── Logs/
├── Licenses/
├── data.json
├── VERSION
├── README.txt
├── CHANGELOG.md
└── THIRD_PARTY_NOTICES.txt
```

`settings.ini` được tạo khi đóng ứng dụng. Đi kèm bản Portable là ZIP mã nguồn tương ứng của Qt, PySide6 và Shiboken6, với SHA-256 riêng.

## Thay đổi trong workspace

- **Tạo mới** `Word_Support.spec`, `requirements-build.txt`, `scripts/build.ps1`, `scripts/build.bat`, `scripts/build_portable.py`, `scripts/package_release.py`, `scripts/verify_release.py`, `scripts/check_portable.py`, `src/diagnostics.py`, `docs/BUILD_GUIDE.md`, `docs/RELEASE_GUIDE.md`, `docs/RELEASE_TEST_REPORT.md`, `docs/THIRD_PARTY_NOTICES.txt`.
- **Chỉnh sửa** `.github/workflows/windows-release.yml`, `.gitignore`, `README.md`, `CHANGELOG.md`, `main.py`, `scripts/build_release.py`, `scripts/smoke_pyside.py`, `src/config.py`, `src/services/converter_service.py`, `src/services/storage_service.py`, `src/ui_pyside/backup_dialog.py`, `src/ui_pyside/templates.py`, `src/ui_pyside/window.py`.
- Gói cũ phân phối mã nguồn và phụ thuộc vào venv. Bản mới gói đầy đủ runtime. Đường dẫn Portable luôn bắt đầu cạnh EXE, hoặc ở kho người dùng chỉ định rõ ràng. Ứng dụng kiểm tra khả năng ghi, tự tạo thư mục, lưu thiết lập cục bộ và có chẩn đoán qua `--verbose`.
- Thao tác đổi tên hoặc chuyển nhóm trong giao diện cập nhật cấu hình tham chiếu. Mẫu bị xóa được chuyển vào `Backups/Deleted Templates`. Hiện kho nhận một cấp thư mục con, tương thích với bộ mẫu, cấu hình trường bắt buộc và định dạng sao lưu v1.
