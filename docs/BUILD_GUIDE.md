# Build Windows Portable

Dùng Windows x64 với desktop truy cập được và CPython 3.15 x64. Công cụ phát hành cài các wheel đã khóa phiên bản trong venv tạm. Hệ thống build tải wheel từ PyPI và mã nguồn thư viện theo SHA-256 đã khóa khi thiếu bản cục bộ.

```powershell
.\scripts\build.ps1
# Hoặc chạy scripts\build.bat
```

Có thể truyền `-Python 'C:\Python315\python.exe'`, `-Wheelhouse` và `-SourceCache` cho PowerShell. Với BAT, dùng `--wheelhouse` và `--source-cache`. Wheelhouse cần đủ wheel trong `requirements-build.txt`. SourceCache cần các tệp được khai báo trong `scripts/package_release.py`. Chạy cả hai tùy chọn để build ngoại tuyến sau khi đã tải tài nguyên. Thư mục đầu ra riêng dưới `dist` gồm thư mục Portable, ZIP cài mới, ZIP cập nhật ứng dụng, ZIP mã nguồn Qt, tệp SHA-256 của từng ZIP, nhật ký build và kết quả kiểm thử.

Lệnh đã dùng để tạo gói bàn giao từ hai cache cục bộ.

```powershell
.\scripts\build.bat --wheelhouse dist/.portable-wheelhouse --source-cache dist/.portable-sources
```

Build kiểm tra môi trường, phụ thuộc, toàn bộ unittest, giao diện PySide6 ở 100%, 125%, 150% và 200% DPI, rồi chạy PyInstaller onedir. ZIP cài mới chứa dữ liệu rỗng và kho mẫu ngoài EXE. Danh mục cài mới lấy từ `release_assets/Các trường.docx`, dành riêng cho nội dung mặc định của bản phát hành. Gói cập nhật chỉ chứa thành phần ứng dụng và tài liệu. Bộ kiểm thử kiểm tra cấu trúc, SHA-256 và CRC, sau đó chạy EXE giải nén từ cả hai gói. Chỉ khi các bước thành công, thư mục staging mới được đưa ra `dist`.

Để tạo ZIP nghiệm thu nội bộ bằng cache cục bộ, dùng tùy chọn `--qa`. Kết quả nằm trong `dist/QA-Portable-*`, với `qa_only` trong báo cáo runtime. Bộ kiểm tra chạy EXE với kho giả lập, gồm mở và lưu kho JSON cũ, Validation, mẫu nhiều cấp và thư mục dữ liệu độc lập qua `--workspace`.

```powershell
.\.venv\Scripts\python.exe -B -X utf8 scripts\build_portable.py --qa --wheelhouse dist/.portable-wheelhouse --source-cache dist/.portable-sources
```

```powershell
.\.venv\Scripts\python.exe -X utf8 scripts\verify_release.py '<đường dẫn ZIP Portable>'
.\.venv\Scripts\python.exe -X utf8 scripts\check_portable.py '<đường dẫn ZIP Portable>' --startup-runs 5
.\.venv\Scripts\python.exe -B -X utf8 -m scripts.benchmark_performance
.\.venv\Scripts\python.exe -B -X utf8 -m scripts.benchmark_release large
```

`RUNTIME_TESTS.json` chứa từng mẫu đo, trung vị thời gian tới cửa sổ chính và working set của EXE với kho trống. So sánh các bản trên cùng máy với cùng số lượt. Benchmark mã nguồn dùng hồ sơ và DOCX tổng hợp. `benchmark_release` nhận `small`, `medium` hoặc `large` và có thể ghi cProfile qua `--profile`.

`scripts/build_release.py` vẫn hỗ trợ gói mã nguồn cũ. Gói Portable dùng tên riêng. Khi bàn giao bản Portable, cung cấp cả gói mã nguồn Qt tương ứng và hai tệp SHA-256. Dữ liệu hồ sơ và biểu mẫu nghiệp vụ được bàn giao qua kênh riêng theo quyền truy cập.

`_internal/docx/templates/default.docx` là tài nguyên trống của thư viện python-docx. Spec giữ tệp này cùng các XML tạo đầu trang, chân trang, bình luận, kiểu và thiết lập. Spec loại bản thư mục mẫu đã giải nén, mô-đun HTML/objectify của lxml và các plugin Qt không dùng. Mỗi lần đổi Qt, PySide6, python-docx hoặc PyInstaller, chạy lại bộ kiểm tra ZIP và EXE để xác nhận tài nguyên runtime.

Kiểm tra bản ZIP trên Windows 11 x64 và trên Windows 10 x64 nếu đơn vị còn triển khai ở đó. Dùng máy sạch ngoài môi trường build để kiểm tra khởi chạy, đường dẫn có dấu, mở hộp thoại tệp, xuất Word/Excel và khôi phục dữ liệu. Qt 6.12 là dòng cuối Qt hỗ trợ Windows 10. [Ma trận Qt cho Windows](https://doc.qt.io/qt-6.12/windows.html)
