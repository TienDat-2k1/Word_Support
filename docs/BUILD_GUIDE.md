# Build Windows Portable

Dùng Windows x64 với desktop truy cập được và CPython 3.15 x64. Công cụ phát hành cài các wheel đã khóa phiên bản trong venv tạm. Hệ thống build tải wheel từ PyPI và mã nguồn thư viện theo SHA-256 đã khóa khi thiếu bản cục bộ.

```powershell
.\scripts\build.ps1
# Hoặc chạy scripts\build.bat
```

Có thể truyền `-Python 'C:\Python315\python.exe'`, `-Wheelhouse` và `-SourceCache` cho PowerShell. Với BAT, dùng `--wheelhouse` và `--source-cache`. Wheelhouse cần đủ wheel trong `requirements-build.txt`. SourceCache cần các tệp được khai báo trong `scripts/package_release.py`. Chạy cả hai tùy chọn để build ngoại tuyến sau khi đã tải tài nguyên. Thư mục đầu ra riêng dưới `dist` gồm bản Portable, ZIP/SHA-256, ZIP mã nguồn Qt/SHA-256, nhật ký build và kết quả kiểm thử.

Lệnh đã dùng để tạo gói bàn giao từ hai cache cục bộ.

```powershell
.\scripts\build.bat --wheelhouse dist/.portable-wheelhouse --source-cache dist/.portable-sources
```

Build kiểm tra môi trường, phụ thuộc, toàn bộ unittest, giao diện PySide6 ở 100%, 125% và 150% DPI, rồi chạy PyInstaller onedir. Nó tạo dữ liệu rỗng, kho mẫu ngoài EXE và tài liệu. Gói được kiểm tra cấu trúc, SHA-256 và CRC trước khi giải nén chạy EXE. Chỉ khi các bước thành công, thư mục staging mới được đưa ra `dist`.

```powershell
.\.venv\Scripts\python.exe -X utf8 scripts\verify_release.py '<đường dẫn ZIP Portable>'
.\.venv\Scripts\python.exe -X utf8 scripts\check_portable.py '<đường dẫn ZIP Portable>'
```

`scripts/build_release.py` vẫn hỗ trợ gói mã nguồn cũ. Gói Portable dùng tên riêng. Khi bàn giao bản Portable, cung cấp cả gói mã nguồn Qt tương ứng và hai tệp SHA-256. Dữ liệu hồ sơ và biểu mẫu nghiệp vụ được bàn giao qua kênh riêng theo quyền truy cập.

`_internal/docx/templates/default.docx` là tài nguyên trống của thư viện python-docx. Kho mẫu tạo tài liệu của Word Support nằm trong `Templates` cạnh EXE.
