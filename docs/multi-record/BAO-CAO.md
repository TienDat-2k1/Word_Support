# Báo cáo triển khai Multi-Record Merge

## Khảo sát và tích hợp

Điểm khôi phục trước thay đổi là commit `cc6ee375b263d1eb2201b49d4d506371599468b3`. Bản ZIP mã nguồn của commit được tạo trước khi chỉnh sửa. Bộ kiểm thử ban đầu đạt 95/95.

| Khu vực | Khảo sát và thay đổi |
| --- | --- |
| Kho hồ sơ | `Store` đọc một tệp JSON, còn giao diện cũ mở hồ sơ theo hàng trong danh sách. Hồ sơ tham gia lựa chọn Multi-Record nhận `profile_id` riêng. Khi kho được lưu, ID đi cùng hồ sơ qua đổi tên, cập nhật, xóa hồ sơ khác và sắp xếp. Bộ chọn gán nguồn theo ID. |
| Parser và bộ giải giá trị | Parser chuẩn hóa nguồn `recordN` và giữ lại tên trường. Bộ giải áp dụng Formatter Registry và Date Expression Engine hiện có sau khi lấy giá trị từ đúng nguồn. Tham chiếu ngày của `age` dùng cùng quy tắc phân nguồn. |
| Quét mẫu và cache | Báo cáo mẫu lưu danh sách trường chung và trường theo từng record, khử trùng lặp trong mỗi nhóm. Cache hiện có nhận diện thay đổi của DOCX từ metadata tệp. Đổi hồ sơ dùng báo cáo đã quét và kiểm tra lại các vị trí phụ thuộc. |
| Template Validator và Data Validation | Lỗi cú pháp đi cùng vị trí thẻ trong Word. Thiếu nguồn là trạng thái của lượt xuất. Cấu hình bắt buộc lưu khóa theo vai trò và tái sử dụng quy tắc kiểm tra dữ liệu gốc. Ô nhập của hồ sơ đang chỉnh sửa dùng tên trường thật. |
| Xuất DOCX và lô mẫu | Mỗi mẫu tạo một tệp Word. Các mẫu trong lô giữ ánh xạ riêng cho tới khi người dùng xác nhận dùng chung. Tác vụ dùng ảnh chụp chỉ đọc cho từng ID đã chọn và một thời điểm tham chiếu. Bộ ghi Word tiếp tục thay thế trong đoạn, bảng lồng, các text run và đầu/chân trang. |
| Giao diện và Excel | Hộp chọn dùng Qt Widgets, QSS hiện có và danh sách tìm kiếm lọc theo tên, ngày sinh hoặc mã hồ sơ. Excel dùng tên trường thật của hồ sơ. Bộ xuất Excel hiện có bỏ qua ID nội bộ và các khóa quy tắc theo vai trò. |

## Tệp triển khai

- Dịch vụ và dữ liệu gồm `placeholder_service.py`, `template_validation_service.py`, `validation_session.py`, `storage_service.py`, `multi_record_service.py` và `export_service.py` trong `src/services`.
- Giao diện gồm `window.py`, `multi_record.py`, `record_model.py`, `required_fields.py` và `templates.py` trong `src/ui_pyside`.
- Kiểm chứng và đóng gói gồm `tests/test_multi_record.py`, `src/diagnostics.py`, `scripts/check_portable.py`, `scripts/benchmark_performance.py` và `scripts/build_release.py`.

## Kiểm thử

- Mã nguồn đạt **102/102**, gồm 95 bài hiện có và 7 bài Multi-Record. Gói mã nguồn cũng đạt 102/102 sau giải nén và cài dependency trong môi trường riêng.
- Parser và validator gồm mẫu cũ, một record, nhiều record, chỉ số cách quãng, ngày tham chiếu chéo, tên tiếng Việt, xung đột với trường cũ, cú pháp sai và toàn bộ 22 formatter hiện có.
- Luồng Qt gồm hồ sơ không liền kề, hai hồ sơ trùng tên, tìm tên không dấu, đổi vai trò, ngăn gán trùng khi mẫu yêu cầu người khác nhau, dùng chung theo xác nhận, hồ sơ bị sửa hoặc bị xóa và xuất từ bản nháp của hồ sơ đang mở.
- Kiểm thử tích hợp kiểm tra xuất chung mẫu cũ và mẫu Multi-Record, quy tắc CCCD riêng từng người, trường bắt buộc có `default`, định dạng text run, bảng lồng, đầu/chân trang, cấu trúc Excel và đối chiếu byte của kho trước và sau lượt xuất thử.
- Mẫu minh họa đã được mở lại bằng `python-docx`. Bảng kết quả có Nguyễn Minh An và Trần Mai Bình, ngày sinh riêng và CCCD giả lập của đúng người. Mẫu dùng ngày tham chiếu 20/12/2026 và cho kết quả tuổi 28 ở vị trí thứ hai.

## Hiệu năng

Đo trên Windows 11, Python 3.15.2, CPU Intel 12 luồng. Bộ đo có 10.000 hồ sơ giả lập và 38 mẫu Word. Bảng ghi trung vị và p95 tính bằng mili giây.

| Tác vụ | Trước · trung vị / p95 | Sau · trung vị / p95 |
| --- | ---: | ---: |
| Tìm trong 10.000 hồ sơ ở màn hình chính | 8,8 / 12,6 | 4,2 / 9,9 |
| Quét 38 mẫu Word, cache lạnh | 933,5 / 1.198,6 | 984,5 / 1.130,5 |
| Quét 38 mẫu Word, cache nóng | 29,8 / 33,9 | 22,4 / 32,9 |
| Kiểm tra trước khi xuất 38 mẫu | 26,5 / 33,8 | 43,6 / 84,8 |
| Xuất 38 mẫu Word thường | 2.007,6 / 2.195,4 | 1.877,7 / 2.084,8 |

Chạy thêm `python -m scripts.benchmark_performance --word-merge` với 12 mẫu, 32 đoạn có thẻ trong mỗi mẫu. Hai lượt đảo thứ tự chạy mã nguồn cũ và mới. Bảng ghi khoảng trung vị qua hai lượt, tính bằng mili giây. Hàng tham chiếu hai người dùng bốn trường chung trong dữ liệu giả lập để giữ số lượng thẻ tương đương giữa hai phiên bản.

| Tác vụ | Trước | Sau |
| --- | ---: | ---: |
| Kiểm tra mẫu thường | 2,4–2,5 | 2,4–2,5 |
| Xuất mẫu thường | 269,2–280,3 | 355,7–464,2 |
| Kiểm tra mẫu hai người, tham chiếu bốn trường chung | 7,8–8,2 | 10,7–11,1 |
| Xuất mẫu hai người, tham chiếu bốn trường chung | 553,2–615,1 | 543,3–609,5 |
| Kiểm tra mẫu hai người với Multi-Record | Chưa hỗ trợ | 10,9–13,9 |
| Xuất mẫu hai người với Multi-Record | Chưa hỗ trợ | 555,2–613,1 |

Kết quả xuất mẫu thường biến động theo tải thử. Lô 38 mẫu nhanh hơn, còn lô 12 mẫu chậm hơn trong hai lượt đo. Kết quả kiểm tra trước xuất cũng chậm hơn ở lô 38 mẫu. Khi đo từng công đoạn trên một mẫu thường, mỗi lượt xuất 65 lần và bỏ 5 lần làm nóng, trung vị quét trong lúc xuất là 1,73–1,81 ms trước thay đổi và 1,77–1,81 ms sau thay đổi. Trung vị kiểm tra dữ liệu lần lượt là 0,059–0,061 ms và 0,062–0,063 ms. Thời gian toàn bộ một tệp lần lượt là 17,95–18,14 ms và 18,13–19,55 ms. Cần đo lại với tải sử dụng thực tế trước khi xác nhận tiêu chí hiệu năng. Chi phí xuất Multi-Record gần với mẫu tham chiếu có cùng số lượng thẻ trong phép đo này.

Với 10.000 hồ sơ giả lập đã nạp vào kho, khởi tạo hộp chọn mất 56,6 ms. Riêng thao tác lọc danh sách có trung vị 0,40 ms và p95 0,52 ms qua 20 truy vấn, mỗi truy vấn trả 100 hồ sơ.

## Giới hạn và vận hành

- ID của hồ sơ cũ tồn tại trong phiên khi mở bộ chọn lần đầu và được ghi vào JSON cùng lần lưu kho tiếp theo. Một phiên mới sẽ cấp lại ID cho hồ sơ cũ chưa từng lưu metadata. Các liên kết vai trò chỉ tồn tại trong lượt xuất, kể cả khi thử lại mẫu lỗi trong lượt đó.
- Bộ chọn kiểm tra phiên bản kho trước khi chốt. Khi kho thay đổi từ ứng dụng khác, hãy dùng **Làm mới hồ sơ** rồi kiểm tra những vị trí cần chọn lại. Các hồ sơ mới được lưu từ phiên khác có thể cần mở lại ứng dụng để chỉnh sửa trên màn hình chính.
- **Mở hồ sơ** kết thúc lượt chọn nguồn hiện tại để quay về trình sửa. Sau khi bổ sung dữ liệu, bắt đầu lượt xuất mới.
- Phạm vi Word tiếp tục theo bộ thay thế hiện tại. Hộp chữ và phần chú thích được Template Validator báo để chuyển thẻ sang vùng có thể điền.

## Đóng gói

Đã dựng và kiểm tra ZIP Portable QA Windows x64 bằng Python 3.15.2, PyInstaller 6.22.3 và wheel ngoại tuyến. Bài kiểm thử EXE sau giải nén đạt, gồm chẩn đoán xuất hai hồ sơ trong cùng một đoạn Word. Kiểm tra giao diện mã nguồn chạy ở DPI 100%, 125%, 150% và 200%. Bản QA dùng phiên bản 1.6.1 trong thư mục riêng, phục vụ xác minh nội bộ.

Xem [cú pháp, ảnh và hai tệp Word minh họa](README.md).
