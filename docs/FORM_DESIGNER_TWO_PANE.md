# Form Designer hai vùng

[Ảnh giao diện thực tế](../dist/designer-two-pane/form-designer.png) · [Hộp thoại thuộc tính](../dist/designer-two-pane/field-properties.png) · [Giao diện xem trước](../dist/designer-two-pane/preview.png)

## Thay đổi

- Danh mục bên trái có checkbox cho từng trường và ba trạng thái cho mỗi nhóm. Tìm kiếm theo tên hoặc alias giữ nguyên lựa chọn của các mục bị lọc. Hai thao tác hàng loạt áp dụng cho toàn bộ danh mục.
- Bảng bên phải có chỉnh nhanh kiểu nhập, độ rộng và bắt buộc. Kéo thả hoặc dùng **Alt+↑** và **Alt+↓** để sắp xếp. Hàng nhóm có menu đổi tên, di chuyển, xóa và chọn số cột. Trường được thêm lại trong cùng lượt chỉnh sửa có thể lấy lại thuộc tính đã dùng.
- Hộp thoại thuộc tính chỉ mở qua bánh răng, nút **Thuộc tính…** hoặc nhấp đúp tên trường. Hủy giữ nguyên bản thiết kế. Mã trường nằm trong phần chi tiết kỹ thuật.
- Chọn phạm vi và cấu hình ngay trên thanh công cụ. Quản lý phiên bản bố cục, nhập hoặc xuất JSON và khôi phục trong menu **Quản lý**. Khi chuyển cấu hình hoặc đóng cửa sổ, người dùng có thể lưu, bỏ thay đổi hoặc hủy thao tác.
- **Xem trước** mới dựng ô nhập và dùng chung renderer với màn hình hồ sơ. Dữ liệu thử theo từng vai trò được giữ riêng với dữ liệu hồ sơ.

## Tương thích

Kho cấu hình tiếp tục dùng lược đồ phiên bản 1. Mở và lưu bố cục cũ giữ các thuộc tính số cột, cột bắt đầu, độ rộng tuyệt đối, chiều cao ô nhiều dòng, nhãn bên trái, kiểu nhập, quy tắc và phạm vi. Với nhóm hai cột, bảng hiện **Nửa dòng** cho trường chiếm một cột. Ở nhóm ba cột, bảng hiện **Theo nhóm** cho một cột và **Tùy chỉnh** cho bố cục đặc biệt. Có thể chỉnh đến từng cột ở tab **Nâng cao**.

Trường bắt buộc theo Word vẫn được áp dụng khi đã bỏ yêu cầu bổ sung trong Form Designer. Trường chưa ánh xạ tiếp tục hiện với cảnh báo tham chiếu. Trường bị bỏ khỏi bố cục vẫn hiện trong ô nhập hồ sơ khi biểu mẫu Word cần đến hoặc hồ sơ có giá trị đã lưu. Các định danh dùng kiểu văn bản và giữ số 0 ở đầu. Thiết lập **Có / Không** tiếp tục dùng cách nhập đã có của renderer.

Lựa chọn, sắp xếp và thuộc tính dùng chung lịch sử hoàn tác. Các thao tác lưu, chuyển cấu hình và xóa cấu hình chạy qua kho cấu hình có khóa ghi và bản sao gần nhất. Field Registry, validation, hồ sơ, Template Studio, Multi-Record Merge, Excel/CSV và bộ máy xuất Word tiếp tục dùng luồng dữ liệu hiện có.

## Hiệu năng

Đo trên Windows bằng Qt offscreen, cùng Field Registry tổng hợp và cùng thao tác ở hai giao diện. Thời gian là trung vị. Số widget tính các ô văn bản và combo trong cửa sổ thiết kế trước khi mở xem trước.

| Thao tác | Ba vùng | Hai vùng |
| --- | ---: | ---: |
| Mở với 120 trường | 118,91 ms | 23,71 ms |
| Đổi thuộc tính một hàng khi có 120 trường | 42,02 ms | 0,72 ms |
| Lọc 120 trường | 1,43 ms | 1,45 ms |
| Mở với 1.000 trường | 909,11 ms | 47,99 ms |
| Đổi thuộc tính một hàng khi có 1.000 trường | 60,10 ms | 1,65 ms |
| Lọc 1.000 trường | 3,69 ms | 3,85 ms |
| Chuyển sang xem trước với 120 trường | 76,11 ms | 88,75 ms |
| Widget nhập trong màn hình thiết kế 120 / 1.000 trường | 142 / 1.022 | 5 / 5 |

Phép đo xem trước của giao diện hai vùng gồm lúc dựng ô nhập theo yêu cầu. Phép đo khởi động kèm quét mẫu riêng ghi nhận 185,5 và 204,0 ms trong hai lượt trên cùng tải. Màn hình chính tải module Designer khi người dùng mở chức năng. Ba tệp Word tổng hợp cho nội dung `word/document.xml` giống nhau giữa hai giao diện.

Trong kiểm tra Portable, trung vị thời gian hiện cửa sổ EXE là 0,557 giây ở bản trước và 0,507 giây ở bản QA hai vùng, mỗi bản chạy ba lần trên cùng máy Windows. [Kết quả kiểm tra EXE](../dist/QA-Portable-1.9.1-20261228T172518Z-rrfdt38z/RUNTIME_TESTS.json)

## Tệp mã nguồn và kiểm thử

- [Cửa sổ Form Designer](../src/ui_pyside/form_designer.py), [bảng kéo thả và delegate](../src/ui_pyside/form_layout_view.py), [hộp thoại thuộc tính](../src/ui_pyside/form_field_properties.py) và [biểu tượng](../src/ui_pyside/icons.py).
- [Kho bố cục](../src/services/form_layout.py) bổ sung thao tác xóa có bản sao. [Chẩn đoán EXE](../src/diagnostics.py) và [kiểm thử hồi quy](../tests/test_form_designer.py) dùng hộp thoại mới, đồng thời kiểm tra mở cấu hình cũ, checkbox, kéo thả, sửa combo trên bảng, xác nhận chưa lưu, chuyển phạm vi và xem trước nhiều hồ sơ.
- Bộ 176 kiểm thử mã nguồn đạt. Tám kiểm thử riêng cho Form Designer cũng đạt ở DPI 100%, 125%, 150% và 200%. Kiểm tra bổ sung ở độ rộng 675 và 1.080 px xác nhận đọc được tên dài qua tooltip, và 20 cửa sổ mở rồi đóng được giải phóng. Ảnh giao diện dùng dữ liệu minh họa.
- [Bản Windows Portable QA](../dist/QA-Portable-1.9.1-20261228T172518Z-rrfdt38z/Word_Support_v1.9.1_Windows_x64_Portable.zip) đã qua kiểm thử EXE thực tế, lưu và mở lại bố cục, Field Registry, di chuyển thư mục và luồng cập nhật ứng dụng.
