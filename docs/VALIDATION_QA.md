# Nghiệm thu formatter và kiểm tra dữ liệu

Mốc trước khi sửa là commit `54eabf30c50262085ce81cfb8f8b189a3b770d6b`, bản 1.4.0 với 86 bài kiểm thử đạt. Các lượt kiểm thử ghi tệp và đo hiệu năng dùng hồ sơ giả lập. Đối chiếu với mốc Git cho thấy nội dung 34 hồ sơ và biểu mẫu thật được giữ nguyên. Chênh lệch trạng thái tick đang có trong kho làm việc được giữ nguyên.

## Rà soát và sửa lỗi

| Khu vực | Kết quả rà soát và thay đổi |
| --- | --- |
| Hồ sơ | Kiểm tra tạo, lưu, mở, sửa, xóa, tìm, lọc và chuyển hồ sơ. Ô nhập giữ giá trị gốc, kể cả khoảng trắng trong mã định danh, để quy tắc kiểm tra có thể phát hiện lỗi. Hồ sơ đang nhập dở vẫn lưu được. |
| Excel | Kiểm tra nhập XLSX/CSV, tạo bảng mẫu, cập nhật bảng đích và xuất toàn bộ kho. Kiểm tra chuỗi có số 0 đầu, số dài, nội dung nhiều dòng và ghi nguyên văn giá trị giống công thức. |
| Biểu mẫu Word | Kiểm tra tìm kiếm, cây nhiều cấp, dấu chọn cha và con, chọn nhiều mẫu, làm mới, cấu hình bắt buộc và báo mẫu lỗi. Dùng cache theo phiên bản tệp như bản trước. Việc chọn hoặc bỏ chọn mẫu sử dụng danh mục đã nạp. |
| Placeholder | Bộ phân tích nhận tham số trong ngoặc, chuỗi có ngoặc kép và tham chiếu trường. Giá trị mặc định chỉ thay dữ liệu thiếu. Số và tiền dùng chung Decimal với Validation. Tính tuổi và định dạng giờ dùng mốc cục bộ được lấy một lần cho cả lượt xuất. |
| Validation | Bảng cấu hình lưu theo đường dẫn của mẫu. Nhập liệu dùng debounce 160 ms và kiểm tra ngay khi rời ô. Bộ kiểm tra lập chỉ mục theo trường và phụ thuộc, gộp lỗi giống nhau và cho biết mẫu nào có điều kiện xung đột. |
| Xuất Word | Kiểm tra lại ở bước chuẩn bị và khi ghi. Hộp lỗi cho đi tới ô nhập hoặc bỏ qua mẫu lỗi nếu còn mẫu hợp lệ. Kiểm thử riêng placeholder bị chia thành nhiều run, trong bảng, đầu trang và chân trang, cùng các tình huống khóa tệp và hủy. |
| Giao diện | Kiểm tra điều hướng, phím tắt, lưu nháp, bộ mẫu, bộ lọc, tiến trình, khả năng hủy và thay đổi DPI. |

Các lỗi đã xử lý gồm việc cắt khoảng trắng trước khi kiểm tra mã, không đưa trường tham chiếu tuổi vào giao diện, đánh giá mọi mẫu khi người dùng gõ, và chặn cả lô khi chỉ một phần mẫu có lỗi dữ liệu.

Danh mục hiện có 47 DOCX và 2 DOC. Hai mẫu trong nhóm `2. Bắt tạm giam` còn lỗi có từ mốc trước. `TG1A - Danh sách giao, nhận trại.docx` có một dấu đóng bị thiếu ở bảng 1, hàng 3, cột 6. `TG3- Phiếu khám sức khỏe.docx` có hai thẻ thiếu dấu đóng trong đoạn 12.

## Formatter và Validation

Các formatter được bổ sung gồm `number`, `money`, `moneytext`, `age`, `default` và `longtime`. Cú pháp, tham số, ngày 29/02, phạm vi số và các tên cũ được trình bày cùng ví dụ. [Cú pháp placeholder](PLACEHOLDERS.md)

| Điều kiện | Tham số |
| --- | --- |
| Chỉ kiểm tra bắt buộc | Giá trị có nội dung |
| Chỉ chứa chữ số | Tùy chọn số chữ số ASCII, ví dụ 12 cho CCCD |
| Đúng số lượng ký tự, độ dài tối thiểu, độ dài tối đa | Một số nguyên dương |
| Khoảng độ dài | Hai số nguyên dương theo thứ tự tăng dần |
| Chỉ chứa chữ cái và dấu cách | Chữ Unicode |
| Ngày tháng hợp lệ | Ngày đầy đủ. Dùng cùng cách đọc ngày với formatter. |
| Thời gian hợp lệ | HH:mm hoặc HH:mm:ss |
| Số hợp lệ, số nguyên | Số tiếng Việt, cùng cách đọc với formatter |
| Giá trị tối thiểu, tối đa, khoảng giá trị | Một hoặc hai số tiếng Việt |
| Email hợp lệ về định dạng | Địa chỉ email ASCII thông dụng |

Chọn một tệp trong cây mẫu, mở **Biểu mẫu → Trường bắt buộc của mẫu…**, đánh dấu **Bắt buộc** rồi chọn điều kiện và nhập tham số. **Dùng gợi ý** chỉ điền khi được bấm. Bỏ dấu chọn để tắt kiểm tra và giữ cấu hình. Dòng **Bỏ cấu hình cũ** xuất hiện khi một trường đã rời khỏi mẫu. Nút **Lưu cấu hình** xác thực tham số rồi ghi cùng kho JSON. Nút **Hủy** giữ nguyên tệp hiện có.

## Dữ liệu và khả năng khôi phục

Ứng dụng dùng `template_required_fields` để lưu trạng thái kích hoạt và `template_validation` để lưu điều kiện có phiên bản. Ví dụ hai mẫu cùng tên trong hai thư mục có khóa riêng. Một điều kiện lưu trong `template_validation` sẽ tạm tắt nếu tên trường vắng trong danh sách bắt buộc.

```json
{
  "template_required_fields": {
    "Tiếp nhận/Mẫu.docx": ["CCCD"]
  },
  "template_validation": {
    "Tiếp nhận/Mẫu.docx": {
      "version": 1,
      "fields": {
        "CCCD": {"kind": "digits", "parameters": ["12"]},
        "Số điện thoại": {"kind": "digits", "parameters": ["10"]}
      }
    }
  }
}
```

Kho cũ được đọc trực tiếp với điều kiện kiểm tra có nội dung. Khi đổi tên hoặc di chuyển qua ứng dụng, cấu hình đi theo đường dẫn mới. Tệp sao lưu và khôi phục mang cả danh sách bắt buộc và điều kiện. Dùng bản sao thư mục ứng dụng và kho JSON để quay lại mốc cũ. [Hướng dẫn sao lưu và quay lui](RELEASE_GUIDE.md#sao-lưu-nâng-cấp-và-quay-lui)

## Tệp đã thay đổi

| Phạm vi | Tệp |
| --- | --- |
| Số, ngày và formatter | `src/services/number_format.py`, `date_expression.py`, `formatter_registry.py`, `placeholder_service.py` |
| Kiểm tra cấu trúc và dữ liệu | `src/services/data_validation.py`, `validation_session.py`, `template_validation_service.py`, `storage_service.py` |
| Hộp thoại và biểu mẫu | `src/ui_pyside/required_fields.py`, `window.py`, `templates.py` |
| Kiểm thử và chẩn đoán | `tests/test_data_validation.py`, `tests/test_placeholder_service.py`, `scripts/smoke_pyside.py`, `scripts/benchmark_performance.py`, `src/diagnostics.py` |
| Hướng dẫn | `README.md`, `docs/PLACEHOLDERS.md`, `docs/VALIDATION_QA.md` |

## Phạm vi và hạn chế

Mỗi trường có một điều kiện bổ sung trong mỗi mẫu. Khi chọn nhiều mẫu, ứng dụng kết hợp các điều kiện theo từng mẫu, phát hiện những xung đột có thể xác định từ kiểu dữ liệu và các giới hạn. CCCD và email chỉ được kiểm tra cấu trúc tại chỗ. Mỗi tên trường trong placeholder là một khai báo, vì vậy ứng dụng cần người dùng đối chiếu khi tên được gõ sai nhưng vẫn tạo thành một tên mới hợp lệ.

Giao diện kiểm tra ngày bắt buộc dùng ngày đầy đủ. Định dạng hiển thị `longday` tiếp tục nhận tháng/năm hoặc năm. Chuyển đổi tệp DOC cũ dùng Microsoft Word hoặc LibreOffice cài sẵn. Windows 10 cần một lượt xác nhận riêng.

## Kiểm thử và đo hiệu năng

Bộ 93 unittest và Qt smoke ở 100%, 125% và 150% DPI đã qua. Bộ kiểm tra bao phủ ngày nhuận, phần thập phân, số lớn, dữ liệu thiếu, dữ liệu Unicode, cấu hình bật/tắt, hủy, khôi phục cấu hình từ bản sao lưu và xuất Word theo điều kiện riêng của từng mẫu. Chẩn đoán mã nguồn với DNS, kết nối và gửi qua socket Python bị chặn đạt cả bảy kiểm tra và ghi nhận 0 lần thử gọi mạng.

Cùng kịch bản trên Windows 11, CPython 3.15.2, với 10.000 hồ sơ và 38 DOCX giả lập. Bảng ghi trung vị và P95 theo mili giây. Hàng kiểm tra ô nhập đo tới lúc trạng thái được cập nhật, bỏ qua thời gian debounce 160 ms đã chọn cho giao diện.

| Tác vụ | Trung vị trước → sau | P95 trước → sau |
| --- | ---: | ---: |
| Khởi động từ mã nguồn | 396,0 → 403,4 | 508,6 → 594,6 |
| Tìm trong 10.000 hồ sơ | 8,6 → 1,8 | 36,0 → 2,1 |
| Đọc JSON 10.000 hồ sơ | 127,8 → 61,1 | 162,4 → 63,3 |
| Duyệt và kiểm tra 38 mẫu từ đầu | 1.030,5 → 441,0 | 1.207,8 → 515,7 |
| Duyệt lại 38 mẫu với cache | 31,4 → 7,9 | 47,5 → 8,9 |
| Kiểm tra trước khi xuất 38 mẫu | 22,4 → 8,9 | 31,8 → 11,9 |
| Sửa một ô bắt buộc dùng chung trong 38 mẫu | 0,4 → 0,1 | 0,7 → 0,2 |
| Xuất 38 DOCX | 1.903,2 → 834,2 | 2.048,8 → 2.044,9 |
| Xuất toàn bộ 10.000 hồ sơ × 16 trường | 7.391,7 → 8.080,5 | 8.409,3 → 8.321,2 |

Đỉnh working set của tiến trình benchmark là 357,2 → 355,3 MiB. Thời gian CPU trung vị khi xuất Word là 1.789,1 → 765,6 ms. Các thao tác kho và Excel cũng biến động giữa các lượt trên cùng máy. Mức chênh riêng của các thao tác đó không đủ để quy về thay đổi mã nguồn. Trung vị đo ở ô nhập giảm trong phép đo với 38 mẫu trùng quy tắc. Khởi động và trung vị Excel tăng trong lượt đo này.

## Đối chiếu kiểm thử và bảo toàn dữ liệu

Kiến trúc trước nâng cấp gồm kho JSON có kiểm tra phiên bản tệp, đọc và ghi DOCX qua python-docx, nhập và xuất XLSX qua openpyxl, cùng giao diện PySide6. Các bước thay đổi từ bản 1.3.3 đến 1.4.0, gồm bộ phân tích placeholder dùng chung, Date Expression Engine và xuất toàn bộ hồ sơ, được đối chiếu trong báo cáo nền. Những thay đổi tiếp theo về số, tiền, tuổi, Validation và giao diện được liệt kê ở trên. [Nghiệm thu 1.4.0](UPGRADE_1.4.0.md)

| Phạm vi nghiệm thu | Bộ kiểm tra |
| --- | --- |
| Cộng trừ ngày, chuyển tháng và năm, cuối tháng, năm nhuận, ngày sinh thiếu thành phần và `longday` | `tests/test_placeholder_service.py`, `tests/test_data_validation.py` |
| Hoa, thường, viết hoa từ tiếng Việt, chuỗi formatter và trường tham chiếu | `tests/test_placeholder_service.py`, `tests/test_data_validation.py` |
| Nhận diện trường, vị trí lỗi, run Word, bảng, đầu và chân trang | `tests/test_word_export.py`, `tests/test_workflows.py` |
| Xuất một lô Word với mẫu hợp lệ và mẫu lỗi, giữ đoạn văn và định dạng ngoài thẻ | `tests/test_word_export.py`, `tests/test_data_validation.py`, `tests/test_tasks.py` |
| Xuất toàn bộ Excel và giữ chuỗi CCCD, số dài, ký tự tiếng Việt | `tests/test_record_export.py`, `scripts/smoke_pyside.py` |
| Lưu, mở, cập nhật và tìm hồ sơ, nhập XLSX/CSV, cập nhật XLSX | `tests/test_workflows.py`, `tests/test_import.py`, `tests/test_xlsx_export.py`, `scripts/smoke_pyside.py` |
| Mẫu nhiều cấp, dữ liệu không hợp lệ, Validation bật/tắt, nháp và cấu hình xung đột | `tests/test_data_validation.py`, `tests/test_word_export.py`, `scripts/smoke_pyside.py` |
| Sao lưu và khôi phục, đọc kho JSON cũ rồi lưu ở định dạng hiện tại | `tests/test_backup.py`, `tests/test_import.py`, `scripts/check_portable.py` |
| Bản đóng gói Windows, shortcut, tệp khóa, chạy từ thư mục có dấu và kho làm việc riêng | `scripts/check_portable.py`, chẩn đoán trong EXE |

Đợt đối chiếu phát hiện hai điểm ở ranh giới nghiệp vụ. Tác vụ xuất toàn bộ hồ sơ giờ buộc tệp đích mang đuôi `.xlsx`, kể cả khi được gọi trực tiếp từ dịch vụ. Với `age(@…)|default(…)`, ngày tham chiếu chỉ bị báo thiếu khi phép tính tuổi thật sự được thực hiện. Giao diện vẫn nhận diện trường tham chiếu và kiểm tra quy tắc Bắt buộc được cấu hình riêng.

Các tệp bổ sung hoặc sửa trong đợt đối chiếu gồm `src/services/record_export_service.py`, `src/services/template_validation_service.py`, `src/diagnostics.py`, `scripts/check_portable.py`, `scripts/build_portable.py`, `tests/test_data_validation.py`, `tests/test_import.py`, `tests/test_record_export.py`, `tests/test_word_export.py`, `docs/BUILD_GUIDE.md`, `docs/PLACEHOLDERS.md` và tài liệu này.

Khi nhập lần đầu từ `du_lieu.json`, bản `data.json.before-import.bak` giữ nguyên từng byte của kho trước nhập. Tệp `du_lieu.json` vẫn dùng được cho việc quay lui. Nếu cần quay lại sau khi đã có thay đổi trên bản mới, sao lưu kho hiện tại rồi mở phiên bản trước với bản sao lưu ở thư mục riêng. [Hướng dẫn sử dụng, sao lưu và quay lui](RELEASE_GUIDE.md#sao-lưu-nâng-cấp-và-quay-lui)

## Kết luận đóng gói

**READY FOR PACKAGING trên Windows 11 x64.** Bản QA onedir được dựng bằng PyInstaller 6.22.3 với wheel cục bộ và tùy chọn `--no-index`. `pip check` đạt. EXE khởi chạy với PATH chỉ gồm thành phần Windows. Chẩn đoán chạy thành công cả với kho trống nằm cạnh EXE và với kho giả lập qua `--workspace` trên đường dẫn có dấu, gồm mẫu nằm sâu hai cấp, trường tham chiếu tuổi và điều kiện CCCD. Dữ liệu kiểm thử của kho giả lập giữ nguyên từng byte. Thư mục ứng dụng QA chứa kho trống, thư mục mẫu trống và thư mục log trống.

PyInstaller báo thiếu một số mô-đun HTML của lxml đã được loại trong spec. Các luồng DOCX/XLSX và Qt đã được xác nhận từ EXE QA onedir ở đợt thử ban đầu.

Đợt đối chiếu cuối tạo ZIP nghiệm thu nội bộ bằng `--qa` từ cache cục bộ. Build sạch đạt **95 unittest**, Qt smoke ở **100%, 125% và 150% DPI**, kiểm tra ZIP rồi chạy EXE giải nén trên **Windows 11 x64 build 26200**. Bộ kiểm tra xác nhận cấu hình Validation, chuyển kho JSON cũ, shortcut, tệp mẫu bị khóa, tên có dấu, cây mẫu sâu 10 cấp và kho độc lập. Trung vị ba lượt khởi động trong quy trình build QA là 0,560 giây với working set 94,5 MiB. Gói ZIP ứng dụng có 34.542.532 byte. Kết quả gốc nằm trong `RUNTIME_TESTS.json` cạnh ZIP.

Tệp `data.json` và 50 tệp trong `Templates` có cùng SHA-256 trước và sau đợt nghiệm thu. Các đầu ra thử nghiệm dùng thư mục tạm hoặc kho QA. Windows 10 vẫn nằm ngoài phạm vi kiểm chứng của đợt này.

Đo thêm bốn lần mở xen kẽ cho mỗi ZIP, cùng máy Windows 11 và cùng kho trống. Gói 1.4.0 trước đợt Validation có trung vị 0,781 giây và working set 93,8 MiB. Gói QA mới có trung vị 0,564 giây và working set 94,6 MiB. Hai gói đều có một mẫu khởi động đầu cao hơn các mẫu còn lại. Kết quả phản ánh lần đo này.
