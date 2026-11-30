# Kế hoạch cải tiến Word Support

Ưu tiên khôi phục khả năng đọc hồ sơ cũ, thiết lập quy trình sao lưu và xác minh gói phát hành. Sau khi ba bước này đạt, cải tiến các luồng nhập Excel/CSV, xuất Word và giao diện theo từng đợt nhỏ. Phạm vi mục tiêu là ứng dụng desktop chạy cục bộ trên Windows cho đến khi có yêu cầu khác về vận hành.

## Hiện trạng phần mềm

| Phạm vi | Kết quả rà soát |
| --- | --- |
| Ứng dụng | `main.py` khởi động PySide6. Giao diện Qt Widgets gọi lớp lưu trữ và các dịch vụ nghiệp vụ dùng chung. Tác vụ đọc và ghi tệp chạy trong luồng nền, với trạng thái cập nhật trên giao diện. |
| Hồ sơ | Bản cài mới lưu trong thư mục riêng theo tài khoản Windows. `WORD_SUPPORT_HOME` cho phép chọn thư mục và bản cài cũ giữ cách tìm dữ liệu cạnh ứng dụng. `Store` quản lý hồ sơ, lịch sử, ghép cột và lựa chọn biểu mẫu trong JSON. Menu **Dữ liệu** tạo bản sao có SHA-256 và khôi phục thông qua màn hình xem trước. |
| Nhập và xuất | Có xem trước, ghép cột và lựa chọn xử lý trùng tên. Giới hạn mỗi lượt nhập là 5.000 dòng và 256 cột. Xuất DOCX giữ định dạng thẻ tách qua nhiều run và xử lý lỗi theo từng mẫu. Chuyển `.doc` qua Microsoft Word đã được kiểm chứng bằng dữ liệu giả trong đợt trước. Nhánh LibreOffice còn cần kiểm chứng. |
| Kiểm thử | Bộ hồi quy gồm 55 bài. Gói Windows 1.1.0 chạy bộ hồi quy và kiểm tra luồng PySide6 sau khi giải nén và cài trong venv mới. |
| Gói và kho mã nguồn | Gói Windows có danh mục tệp được phép và SHA-256. Hồ sơ và mẫu được bàn giao riêng. Bản 1.1.4 đã dọn bộ nhớ đệm Python khỏi cây làm việc. Xem phần quản lý kho bên dưới về `data.json`. |

## Kiến trúc mục tiêu

- **Giao diện PySide6** quản lý hiển thị, sự kiện và trạng thái tác vụ. Luồng giao diện nhận kết quả xử lý và cập nhật widget. Tác vụ nền nhận yêu cầu độc lập với Qt.
- **Dịch vụ nghiệp vụ** điều phối hồ sơ, bản xem trước và giao dịch nhập, kiểm tra mẫu và xuất Word. Dùng chung quy tắc kiểm tra dữ liệu giữa giao diện, tác vụ nền và bộ kiểm thử.
- **Lưu trữ cục bộ** dùng JSON với phiên bản cấu trúc và đường nâng cấp có kiểm chứng. Tách truy cập tệp, sao lưu và phục hồi khỏi giao diện. Đánh giá SQLite sau khi đo được giới hạn của JSON hoặc xác nhận nhu cầu truy vấn và giao dịch cao hơn.
- **Tích hợp tệp** giữ các thao tác CSV, Excel, DOCX và Word hoặc LibreOffice trong các mô-đun dịch vụ hiện có. Dữ liệu đi qua kiểm tra kích thước, định dạng và quyền truy cập trước khi ghi.
- **Phát hành** quản lý mã nguồn, gói cài, dữ liệu người dùng và mẫu được duyệt ở các vị trí riêng. Nhật ký chẩn đoán chỉ lưu thông tin vận hành đã lọc, chẳng hạn loại tác vụ, số dòng, thời lượng và mã lỗi.

## Giai đoạn và thứ tự ưu tiên

**P0** chặn phát hành · **P1** cải tiến vận hành sau khi qua các cổng an toàn · **P2** mở rộng dựa trên số đo hoặc nhu cầu đã xác nhận.

| Mã | Ưu tiên | Giai đoạn | Phụ thuộc triển khai | Kết quả bàn giao |
| --- | --- | --- | --- | --- |
| G0 | P0 | Khôi phục tương thích dữ liệu | — | Hoàn tất. Đọc được hồ sơ cũ và 12/12 bài kiểm thử đạt |
| G1 | P0 | Cô lập dữ liệu và phục hồi | G0 | Hoàn tất diễn tập sao lưu, kiểm tra SHA-256 và mở lại dữ liệu phục hồi trong thư mục mới |
| G2 | P0 | Chuẩn hóa phát hành Windows | G0, G1 | Gói 1.0.0 đạt nghiệm thu cục bộ sau giải nén. Lần chạy GitHub Actions từ xa còn cần xác nhận |
| G3 | P1 | Nhập Excel/CSV có kiểm soát | G0, G1 | Hoàn tất trên mã nguồn. Xem trước khớp kết quả ghi, có báo cáo dòng/cột và sao lưu từng lô |
| G4 | P1 | Kiểm tra mẫu và xuất Word | G0 | Hoàn tất trên mã nguồn. Có chẩn đoán, kết quả theo mẫu và thử lại từng mẫu lỗi |
| G5 | P1 | Trải nghiệm và phản hồi giao diện | G3, G4 cho tích hợp tác vụ | Hoàn tất trên mã nguồn. Có phím tắt, tiến trình chung và dừng theo từng tệp |
| G6 | P2 | Đo tải và quyết định lưu trữ | G1, G3, G5 | Số đo trên dữ liệu giả và quyết định giữ JSON hoặc thử SQLite |

G2, G3 và G4 có thể triển khai song song khi đạt các phụ thuộc tương ứng. Các phần bố cục và điều hướng của G5 có thể phát triển song song với G3–G4 bằng kết quả tác vụ giả. Từng giai đoạn dùng dữ liệu thử riêng, có thể nghiệm thu mà không cần chạy các giai đoạn sau.

### G0 · Khôi phục tương thích dữ liệu

- **Công việc** — sửa thứ tự chọn nguồn khi mở hồ sơ. Đọc `data.json` nếu có, đọc `du_lieu.json` khi thiếu tệp chính. Khi lưu, ghi vào tệp chính qua cơ chế ghi hiện có. Bổ sung thông báo cho trường hợp tệp chính hỏng và ca kiểm thử theo `WORD_SUPPORT_HOME`.
- **Chỉnh sửa** — `src/services/storage_service.py`, `tests/test_workflows.py` và hướng dẫn nâng cấp trong `README.md`.
- **Nghiệm thu** — kiểm tra bốn trường hợp gồm thư mục trống, chỉ có tệp cũ, có cả hai tệp và tệp chính hỏng. Hồ sơ cũ, trường động và cấu hình ghép cột được giữ qua một vòng mở–lưu. Tệp nguồn cũ giữ nguyên và cả bộ hồi quy đạt.
- **Khôi phục** — nếu phát hiện sai khác sau nâng cấp, dừng ghi, lưu riêng cả hai tệp và đối chiếu hồ sơ trước khi chọn bản khôi phục.

### G1 · Cô lập dữ liệu và diễn tập khôi phục

- **Công việc** — xác định danh mục dữ liệu cần bảo vệ, gồm hồ sơ, mẫu, bản sao lưu và tài liệu xuất. Chuẩn hóa thư mục dữ liệu riêng theo người dùng, giữ đường tương thích cho bản cài cũ. Tạo bản sao lưu có phiên bản và mã kiểm tra toàn vẹn, thêm bước xem trước kết quả trước khi khôi phục. Rà soát tệp đã theo dõi trong Git, lập phương án ngừng theo dõi dữ liệu và cache, đánh giá riêng phạm vi lịch sử và bản sao từ xa trước khi xử lý.
- **Chỉnh sửa** — `src/config.py`, `src/services/storage_service.py`, `src/ui/app.py`, `.gitignore`, `README.md`.
- **Phát triển mới** — `src/services/backup_service.py`, `src/ui/backup_dialog.py` và `tests/test_backup.py`.
- **Nghiệm thu** — khôi phục được hồ sơ, lựa chọn và mẫu trên một thư mục trống. Bản sao hỏng hoặc sai mã kiểm tra bị từ chối trước khi chạm dữ liệu hiện hành. Mã kiểm tra trước và sau khôi phục khớp với danh mục. Bản sao lưu có vị trí lưu và quyền truy cập được xác định.
- **Khôi phục** — chọn đích mới và kiểm tra trước khi trỏ `WORD_SUPPORT_HOME` sang dữ liệu phục hồi. Có thể quay về đường dẫn cũ nếu đối chiếu thất bại.
- **Kết quả** — đã xác nhận kết quả trên dữ liệu giả bằng dịch vụ và qua menu Tkinter, gồm hủy sau xem trước, khôi phục và mở lại. Phương án quản lý `data.json` nằm trong phần bảo trì kho bên dưới.

### G2 · Chuẩn hóa phát hành Windows

- **Công việc** — tự động hóa kiểm thử, kiểm tra phụ thuộc, dựng ZIP và kiểm tra danh mục gói. Thêm phiên bản phát hành, SHA-256, ghi chú nâng cấp và hướng dẫn quay lui. Xác nhận cài đặt bằng tài khoản thường trên Windows sạch.
- **Chỉnh sửa** — `scripts/build_release.py`, `requirements.txt`, `README.md`.
- **Phát triển mới** — `VERSION`, `CHANGELOG.md`, `.github/workflows/windows-release.yml`, `scripts/check_release.py`, `scripts/smoke_release.py` và `tests/test_release.py`.
- **Nghiệm thu** — cài thành công từ gói mới trên môi trường sạch, mở ứng dụng rồi nhập và xuất thử bằng dữ liệu giả. Kiểm tra tự động xác nhận gói chỉ có tệp trong danh mục được phép. Gói chứa mã nguồn và hướng dẫn, dữ liệu thực được bàn giao qua kênh riêng theo quyền truy cập.
- **Khôi phục** — giữ ZIP, mã kiểm tra và hướng dẫn của bản ổn định trước. Thử chạy lại bản cũ với bản chụp tương thích trước khi dùng cho dữ liệu thật.
- **Kết quả** — chạy toàn bộ kiểm thử và luồng nhập Excel → lưu hồ sơ → xuất DOCX qua `main.py` từ gói đã giải nén, với venv riêng và tài khoản Windows không có quyền quản trị. Đã mở lại hồ sơ, ghép cột và mẫu sau phục hồi bằng ZIP trước. Gói bàn giao khớp byte với gói đã thử. GitHub Actions đã được cấu hình trong workspace và còn cần xác nhận trên runner từ xa.

### G3 · Kiểm soát nhập Excel và CSV

- **Công việc** — dùng chung kế hoạch nhập giữa xem trước và ghi. Hiện số dòng, cột và nguyên nhân lỗi có thể sửa. Báo rõ khi chạm giới hạn và cho người dùng xác nhận phạm vi nhập. Ghi hồ sơ và lựa chọn ghép cột theo một giao dịch hoặc báo riêng kết quả của từng phần.
- **Chỉnh sửa** — `src/services/import_service.py`, `src/services/storage_service.py`, `src/ui/records_panel.py`, `src/ui/import_dialog.py`, `src/ui/mapping_dialog.py`.
- **Phát triển mới** — bộ dữ liệu hồi quy nhập hàng loạt và kiểm thử giao dịch. Giữ quy tắc nhập trong dịch vụ hiện có.
- **Nghiệm thu** — xem trước khớp với kết quả lưu theo từng chế độ trùng tên. Kiểm tra tiếng Việt, số 0 đầu, dòng trống, cột ghép trùng và tệp vượt giới hạn. Mô phỏng lỗi ghi và thay đổi đồng thời, xác nhận dữ liệu khôi phục được và người dùng nhận thông báo có thể xử lý.
- **Khôi phục** — giữ bản sao trước từng đợt nhập. Nếu phát hiện dữ liệu sai sau khi đã có chỉnh sửa mới, đối chiếu các hồ sơ trong lô và các thay đổi mới trước khi khôi phục để tránh xóa nhầm.
- **Kết quả** — đã kiểm chứng ba chế độ trùng tên, cảnh báo phạm vi đọc, lỗi ghi và xung đột giữa các phiên. Chạy thử giao diện xác nhận báo cáo dòng/cột, yêu cầu chấp nhận giới hạn và ghi đúng dòng đã chọn. Bộ kiểm thử được bổ sung vào danh mục gói và luồng kiểm tra khởi chạy.

### G4 · Kiểm tra biểu mẫu và kiểm chứng xuất Word

- **Công việc** — kiểm tra thẻ và biến thể định dạng trước khi xuất, hiển thị mẫu có lỗi, trường thiếu và phạm vi nội dung hỗ trợ. Giữ kết quả đã xuất thành công và cho phép thử lại các mẫu lỗi. Tạo ma trận kiểm thử `.doc` qua Word và LibreOffice với cùng bộ tệp tổng hợp.
- **Chỉnh sửa** — `src/services/template_service.py`, `src/services/word_service.py`, `src/services/export_service.py`, `src/services/converter_service.py`, `src/ui/templates_panel.py`, `src/ui/app.py`.
- **Phát triển mới** — `src/services/template_validation_service.py`, `src/ui/export_dialog.py` và các mẫu dựng tại chỗ trong `tests/test_word_export.py`.
- **Nghiệm thu** — kiểm tra định dạng, đầu/chân trang, bảng gộp, liên kết và các trường ngày. Kết quả xuất theo lô báo đúng từng mẫu thành công hoặc lỗi, tệp đích có sẵn được giữ. Với từng bộ chuyển đổi, xác nhận tệp đầu ra mở được và giữ bố cục theo mẫu đối chiếu, hoặc ghi nhận rõ phạm vi hỗ trợ đã xác nhận.
- **Khôi phục** — lưu mẫu đã duyệt theo phiên bản. Khi phát hiện bố cục sai, quay lại mẫu và bộ xử lý trước rồi tái xuất vào thư mục riêng để đối chiếu.
- **Kết quả** — kiểm tra 38 mẫu DOCX hiện có cho thấy 4 mẫu có lỗi dấu thẻ. Kiểm thử Tkinter xác nhận sửa và xuất lại mẫu lỗi mà giữ nguyên tệp đã xuất. Microsoft Word đã được kiểm chứng trên tệp DOC tổng hợp. Ca thử Word giữ chữ đậm, lề trái, đầu/chân trang và bảng có ô gộp. Các ca LibreOffice mô phỏng hồ sơ riêng, đầu ra lỗi và chuyển tiếp sang Word. Đối chiếu bố cục thực cần máy có LibreOffice.

### G5 · Giao diện và tiến trình thao tác tại thời điểm triển khai

- **Công việc** — thống nhất luồng chọn hồ sơ → nhập thông tin → chọn mẫu → xuất. Làm rõ hành động chính, lỗi cạnh trường và thứ tự focus. Bổ sung trạng thái tiến trình theo lô, phân biệt hủy trước lúc ghi với dừng sau từng tệp đã hoàn tất. Giữ xử lý nặng ở luồng nền.
- **Chỉnh sửa** — `src/ui/app.py`, `src/ui/form_panel.py`, `src/ui/records_panel.py`, `src/ui/templates_panel.py`, `src/ui/widgets.py`. Đồng bộ với hai hộp thoại nhập.
- **Phát triển mới** — `src/services/task_service.py`, `src/ui/task_dialog.py`, `tests/test_tasks.py` và `scripts/smoke_ui.py`.
- **Nghiệm thu** — có thể mở, sửa, lưu và xuất hồ sơ bằng bàn phím. Giao diện đọc được tại mức hiển thị Windows 100%, 125% và 150%. Kiểm tra hủy trước lúc ghi và dừng sau một tệp, xác nhận trạng thái phản ánh đúng kết quả. Kiểm tra cảnh báo bản nháp khi chuyển hồ sơ và đóng cửa sổ.
- **Khôi phục** — triển khai riêng từng luồng giao diện và giữ hợp đồng lưu trữ tương thích, để quay lại bản trước mà vẫn mở được dữ liệu cùng phiên bản.
- **Kết quả** — kiểm thử bàn phím, trạng thái focus và hộp thoại tại mức thu phóng Tk mô phỏng 100%, 125% và 150% trên Windows. Đã xác minh giữ bản nháp khi hủy chuyển hoặc đóng, hủy đọc trước khi ghi, dừng sau tệp đang xuất và tiếp tục đúng phần còn lại. Bài kiểm tra Tkinter được đưa vào bước nghiệm thu gói sau giải nén.

### G6 · Đo hiệu năng và quyết định lưu trữ

- **Công việc** — đo thời gian mở ứng dụng, tìm hồ sơ, xem trước 5.000 dòng và xuất lô 38 mẫu giả trên máy đại diện. Ghi cấu hình máy, dữ liệu thử và thời gian trung vị cùng p95. Tối ưu điểm nghẽn đã đo, chẳng hạn lọc danh sách và tái sử dụng chỉ mục mẫu.
- **Chỉnh sửa** — mô-đun xác định từ kết quả đo, trước hết xem `src/services/storage_service.py`, `src/services/import_service.py` và các panel danh sách.
- **Phát triển mới** — script đo hiệu năng với dữ liệu giả. Nếu JSON không đạt ngưỡng đã thống nhất sau tối ưu, mới phát triển lớp truy cập SQLite và công cụ chuyển đổi hai chiều.
- **Nghiệm thu** — có kết quả trước/sau trên cùng máy và dữ liệu thử. Đề xuất mục tiêu ban đầu là p95 tìm hồ sơ dưới 200 ms với 10.000 hồ sơ giả và giao diện tiếp tục nhận thao tác khi đọc lô 5.000 dòng. Các ngưỡng được xác nhận trên máy mục tiêu trước khi dùng làm cổng phát hành. Nếu thử SQLite, đối chiếu số hồ sơ, trường động, lựa chọn và ghép cột sau chuyển đổi và sau khi quay lui.
- **Khôi phục** — giữ JSON làm bản chụp trước chuyển đổi. Nếu đã phát sinh dữ liệu mới trong SQLite, xuất và đối chiếu phần thay đổi trước khi quay lại JSON.

#### Kết quả đo trước và sau

Chạy `.\.venv\Scripts\python.exe -B -X utf8 -m scripts.benchmark_performance` trước và sau trên cùng máy để đối chiếu. Số liệu dưới đây dùng Windows 11 build 26200, Intel Family 6 Model 186 với 12 CPU logic, Python 3.15.2 và Qt offscreen. Mỗi phép đo chạy 20 lượt, với mốc trước tại commit `011281b`. Dữ liệu được tạo trong thư mục tạm gồm 10.000 hồ sơ có 16 trường, CSV 5.000 dòng và 38 mẫu Word chứa văn bản và bảng.

| Tác vụ | Trước, trung vị / p95 (ms) | Sau, trung vị / p95 (ms) |
| --- | ---: | ---: |
| Tạo tiến trình và mở cửa sổ đầu tiên | 678,2 / 905,7 | 386,1 / 417,9 |
| Tìm theo tên trong 10.000 hồ sơ | 25,7 / 27,8 | 2,5 / 3,9 |
| Đọc JSON định dạng cũ | 61,3 / 70,1 | 64,3 / 73,1 |
| Ghi JSON 10.000 hồ sơ | 73,5 / 84,4 | 69,7 / 77,4 |
| Đọc lại JSON sau khi ghi | 59,6 / 65,5 | 58,5 / 69,2 |
| Đọc và chuẩn bị xem trước 5.000 dòng CSV | 20,9 / 46,9 | 22,3 / 43,9 |
| Quét 38 mẫu lần đầu | 339,3 / 433,0 | 375,5 / 421,6 |
| Quét lại 38 mẫu với bộ nhớ đệm | 7,4 / 8,9 | 7,7 / 9,4 |
| Kiểm tra trước khi xuất 38 mẫu sau khi quét | 321,8 / 350,7 | 6,6 / 10,2 |
| Ghi 38 tài liệu Word | 736,6 / 804,0 | 687,2 / 765,8 |

Khởi động và quét mẫu được đo riêng. Bước kiểm tra trước khi xuất dùng báo cáo đã quét nếu thông tin tệp khớp. Bước ghi kiểm tra bản mẫu hiện tại. JSON sau khi ghi giảm từ 8.802.463 còn 6.872.419 byte. Trung vị đọc JSON cũ, xem trước CSV và quét mẫu lần đầu cao hơn ở lượt đo sau. Các số liệu này dùng để đối chiếu trên máy thử.

## G5.1 · Chuyển hoàn toàn sang PySide6

| Bước | Ưu tiên | Phụ thuộc | Tiêu chí nghiệm thu |
| --- | --- | --- | --- |
| Qt1 · Hồ sơ và điểm khởi chạy | P0 | G0 | `main.py` mở được dữ liệu cũ, giữ bản nháp khi hủy và lưu dữ liệu qua `Store`. |
| Qt2 · Nhập và sao lưu | P0 | Qt1, G1, G3 | Ghép cột, áp dụng các dòng đã chọn, sao lưu trước khi ghi và khôi phục vào thư mục mới. |
| Qt3 · Biểu mẫu và kết quả xuất | P1 | Qt1, G4 | Thêm và chuyển nhóm mẫu. Kiểm tra từng kết quả, thử lại mẫu lỗi hoặc tiếp tục mẫu chưa xuất. |
| Qt4 · Gói Windows và hồi quy | P0 | Qt2, Qt3, G2 | Giải nén, cài trong venv mới, chạy hồi quy và kiểm tra giao diện Qt ở 100%, 125%, 150%. |

`src/ui_pyside/window.py` quản lý cửa sổ, các phím tắt và biểu mẫu nhập hồ sơ. `import_dialog.py`, `backup_dialog.py`, `templates.py`, `export_dialog.py` và `progress.py` đảm nhiệm các luồng chuyên biệt. `main.py`, `requirements.txt` và hai script phát hành dùng PySide6. Từ bản 1.1.4, dùng `main.py --workspace` để mở thư mục từng dùng với bản thử.

Kiểm tra bằng dữ liệu tổng hợp và bản sao đã xác minh trước khi dùng hồ sơ thật. Nếu cần quay lui, giữ bản sao dữ liệu mới nhất và mở một thư mục phục hồi riêng bằng gói cũ. Các mức DPI đang được kiểm tra qua chế độ Qt offscreen. Bố cục hộp thoại Windows trên màn hình thật thuộc phạm vi nghiệm thu máy đích.

### G7 · Bộ biểu mẫu theo quy trình

- **Ưu tiên P1**, phụ thuộc G0, G1, G4 và giao diện PySide6.
- **Quản lý** — tạo, đổi tên, thay đổi danh sách có thứ tự và xóa bộ. Lưu trong JSON của kho hồ sơ và đọc được các kho cũ chưa có bộ.
- **Sử dụng** — chọn bộ để đánh dấu đúng các mẫu. Tiền kiểm và xuất theo thứ tự đã lưu. Khi tệp bị đổi đường dẫn, hiển thị cảnh báo và yêu cầu sửa bộ trước khi xuất.
- **Nghiệm thu** — kiểm tra thứ tự trong DOCX xuất theo lô, dữ liệu sau mở lại, xung đột khi ghi và sao lưu–khôi phục. Kiểm tra chọn thủ công và xóa cấu hình bộ mà giữ các tệp mẫu.

### G8 · Danh sách trường cần hoàn tất

- **Ưu tiên P1**, phụ thuộc G0, G4 và giao diện PySide6.
- **Quản lý** — lưu danh sách trường bắt buộc theo đường dẫn tương đối của từng mẫu. Kho cũ mặc định chưa khai báo trường bắt buộc.
- **Sử dụng** — báo theo mẫu và đưa focus tới trường đang thiếu hoặc sai định dạng. Kiểm tra trước khi xuất và đối chiếu lại với mẫu khi ghi.
- **Nghiệm thu** — kiểm tra báo thiếu theo mẫu, điều hướng tới ô, ngày không hợp lệ, thẻ bị bỏ, giữ cấu hình khi chuyển nhóm và sao lưu–khôi phục. Cho phép tiếp tục xuất khi các trường bắt buộc đã đạt.

## Rủi ro triển khai

| Rủi ro | Kiểm soát và dấu hiệu cần dừng |
| --- | --- |
| Mất hồ sơ khi nâng cấp hoặc hai phiên cùng ghi | Kiểm tra thứ tự nguồn, xung đột ghi và so sánh dữ liệu trước/sau. Dừng phát hành nếu có hồ sơ sai khác ngoài kế hoạch. |
| Dữ liệu cá nhân xuất hiện trong Git, bản sao lưu, nhật ký hoặc ZIP | Dùng dữ liệu giả khi kiểm thử, kiểm danh mục gói, phân quyền thư mục và lọc nhật ký. Dừng phân phối khi tìm thấy tệp hoặc giá trị ngoài phạm vi đã duyệt. |
| Excel làm mất số 0 đầu, ghép cột sai hoặc bị cắt dữ liệu | Báo kiểu dữ liệu, hiển thị các dòng bị bỏ qua và kiểm tra bản xem trước so với kết quả ghi. |
| Mẫu Word thay đổi bố cục hoặc bị khóa | Dùng mẫu đối chiếu đã duyệt và kiểm tra theo từng bộ chuyển đổi. Đánh dấu mẫu lỗi và giữ kết quả thành công theo lô. |
| Quay lui làm mất dữ liệu phát sinh sau nâng cấp | Chụp dữ liệu trước khi quay lui, so sánh khả năng đọc của bản cũ và hợp nhất phần thay đổi khi cần. |
| Đóng gói chạy được trên máy phát triển nhưng lỗi tại máy đích | Kiểm tra bản ZIP đã giải nén trên Windows sạch bằng tài khoản thường, với và không có Microsoft Word. |

## Kiểm thử, khôi phục và cổng phát hành

1. **Mỗi giai đoạn** — chạy bộ hồi quy chung và các ca được nêu trong tiêu chí giai đoạn. Dùng thư mục tạm và dữ liệu giả. Ghi kết quả đạt, lỗi còn mở và phạm vi đã xác minh.
2. **Trước phát hành** — tất cả mục P0 đã đạt. Cài gói sạch, kiểm tra mở–lưu–mở lại hồ sơ, nhập Excel/CSV, xuất DOCX và diễn tập sao lưu–khôi phục. Chạy kiểm tra phụ thuộc và ghi rõ tình trạng xác minh Word hoặc LibreOffice theo môi trường triển khai.
3. **Khi phát hành thử** — tạo bản sao kiểm tra toàn vẹn, thử với một nhóm người dùng nhỏ, lưu kết quả kiểm tra số lượng hồ sơ và mẫu. Mở rộng sau khi xử lý hết lỗi chặn phát hành.
4. **Khi quay lui** — dừng ghi, giữ bản chụp từ phiên bản hiện tại, xác định dữ liệu phát sinh, kiểm tra và phục hồi lên thư mục riêng. Đối chiếu hồ sơ, lựa chọn, mẫu và một lượt xuất trước khi đưa bản khôi phục vào sử dụng.


## Bảo trì kho và phát hành

Các đường dẫn Tkinter trong kết quả G1–G5 ghi lại cấu trúc thời điểm triển khai. Mã giao diện hiện hành nằm dưới `src/ui_pyside/`, kiểm tra giao diện nằm ở `scripts/smoke_pyside.py`.

`data.json` trong bản sao làm việc đã có thay đổi cục bộ. Đợt dọn mã 1.1.4 giữ tệp này và thư mục biểu mẫu nghiệp vụ. G1 từng thấy `data.json` trong hai commit thuộc tham chiếu cục bộ `origin/main`. Nếu cần ngừng theo dõi, sao lưu và thử khôi phục dữ liệu trước, rồi xử lý trong một thay đổi riêng có xét đến người dùng các bản sao kho khác. Việc ngừng theo dõi chỉ áp dụng từ commit thực hiện trở đi.

Để dựng và nghiệm thu gói Windows, cập nhật `VERSION` và `CHANGELOG.md`, rồi chạy các lệnh dưới đây.

```powershell
$archive = py -3.15 -B scripts/build_release.py
py -3.15 -B scripts/build_release.py --verify $archive
py -3.15 -B scripts/check_release.py $archive
```

Quy trình giải nén gói vào thư mục tạm, cài phụ thuộc trong môi trường Python mới, chạy hồi quy và chạy kiểm tra PySide6 bằng dữ liệu tổng hợp ở mức thu phóng mô phỏng 100%, 125% và 150%. Truyền `--wheelhouse` cùng đường dẫn thư mục chứa wheel để kiểm tra ngoại tuyến. GitHub Actions trên Windows kiểm tra phụ thuộc và lưu gói đạt yêu cầu từ nhánh `main`.
