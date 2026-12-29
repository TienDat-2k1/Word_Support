# Rà soát và phát hành Word Support 1.9.1

## A. Kiến trúc và tính nhất quán

Phân tích cú pháp Python của 61 module trong `src` cho thấy các import trực tiếp ở cấp module không tạo vòng. Kiểm tra mở, chỉnh thuộc tính, undo và xem trước ở 20 cửa sổ Form Designer liên tiếp xác nhận cả 20 cửa sổ được giải phóng sau khi xử lý sự kiện đóng.

| Luồng | Kết quả rà soát |
| --- | --- |
| `Templates/Các trường.docx` → Field Registry | Parser dùng chung cú pháp Word. Registry giữ mã ổn định, alias và tên cũ. Danh mục gốc được loại khỏi cây biểu mẫu. Cache theo trạng thái tệp và trình theo dõi thư mục xử lý việc Word ghi lại tài liệu. Bản lỗi giữ Registry hợp lệ gần nhất khi bản đó có sẵn. |
| Registry → Form Designer → hồ sơ | Bố cục lưu mã trường, tách khỏi giá trị hồ sơ. Renderer chia sẻ widget chuỗi và lưới thích ứng giữa xem trước và ô nhập. Bố cục ưu tiên mẫu cụ thể, bộ đang dùng, hồ sơ cá nhân rồi cấu hình chung. Khi nhiều mẫu có cùng trường, thứ tự đường dẫn quyết định bố cục được lấy. |
| Hồ sơ → Word và Template Studio | Các quy tắc Registry, Form Designer và quy tắc Word cùng kiểm tra dữ liệu gốc. Formatter chạy lúc kết xuất. Template Studio vẫn sử dụng bộ xử lý Word runs và nhật ký khôi phục khi lưu. Mỗi vai trò trong Multi-Record Merge trỏ đến ảnh chụp của một nguồn hồ sơ. |
| Kho dữ liệu, vụ việc và Excel/CSV | Store giữ khóa dữ liệu cũ, mã hồ sơ và liên kết theo ID. Excel dùng ánh xạ và kiểm tra phiên bản tệp đích, với đường riêng cho mã định danh dạng văn bản. Bản sao lưu kiểm tra cấu hình và checksum trước khi phục hồi sang thư mục khác. |
| Windows Portable | PyInstaller OneDir đóng gói Python và Qt. Kho dữ liệu nằm cạnh EXE hoặc dưới đường dẫn `--workspace`. Gói cập nhật chỉ mang ứng dụng và tài liệu. Tệp Word danh mục của bản cài mới nằm trong `Templates`. |

## B. Phát hiện và khắc phục

| Mức độ | Vấn đề và nguyên nhân | Xử lý |
| --- | --- | --- |
| Critical | 0 lỗi được ghi nhận qua bộ kiểm thử phát hành | Theo dõi qua bộ kiểm thử dữ liệu và kết quả Word |
| High | Ô chỉ đọc có thể thiếu hoặc sai giá trị mà người dùng cần sửa để xuất Word | Ô lỗi được phép sửa trong lượt nhập. Quy tắc gốc tiếp tục được kiểm tra trước khi xuất Word. |
| High | Sửa từ cửa sổ kiểm tra lô chỉ so sánh tên khóa nguyên văn, làm sót mẫu dùng tên chuẩn, alias hoặc cùng hồ sơ ở một vai trò khác | Dùng định danh trường và ID hồ sơ để làm mới tập mẫu liên quan. Điểm nhảy từ danh sách trường còn thiếu cũng phân giải khóa ô nhập. |
| Medium | Một số đối tượng JSON rỗng được chấp nhận như danh sách, khiến kho Registry hoặc bố cục sai cấu trúc trông như kho trống hợp lệ | Kiểm tra kiểu và phiên bản khi nạp. Kho bố cục lỗi chuyển về mặc định và có thao tác phục hồi bản trước. Khi lưu thay tệp lỗi, giữ bản lỗi riêng để đối chiếu. |
| Medium | Mỗi lần nhập lại tổng hợp quy tắc bố cục và kiểm tra tiến độ của cả biểu mẫu, kể cả trường chỉ có thuộc tính hiển thị | Lập chỉ mục quy tắc theo trường và phạm vi. Tái sử dụng trạng thái tiến độ cho các ô chưa thay đổi. |
| Low | Nhãn trường dài có thể ép rộng vùng thiết kế | Ô chọn trường co theo lưới và có tooltip chứa nhãn đầy đủ. |

## C. Hiệu năng trước và sau

Đo trên cùng máy Windows với Qt offscreen, 120 trường, 30 hồ sơ tổng hợp và ba mẫu có đoạn văn, bảng, đầu trang và chân trang. Mỗi cột là khoảng giữa hai trung vị của hai lượt chạy. Lượt thứ hai đảo thứ tự chạy để kiểm tra ảnh hưởng của môi trường. Các giá trị tính bằng mili giây, trừ dòng bộ nhớ.

| Thao tác | Baseline 1.9.0 | Sau sửa 1.9.1 |
| --- | ---: | ---: |
| Nạp Registry và phân tích DOCX danh mục | 14,64–14,97 | 14,70–15,15 |
| Quét và phân tích 3 mẫu | 25,44–25,67 | 25,18–25,21 |
| Khởi động cửa sổ và quét mẫu | 182,20–183,83 | 184,01–237,32 |
| Dựng lại 120 ô nhập | 125,37–125,41 | 133,62–133,89 |
| Mở Designer với 120 trường | 118,33–118,50 | 115,05–120,09 |
| Chuyển hồ sơ | 6,05–11,95 | 5,31–6,16 |
| Chuyển mẫu | 6,58–6,75 | 5,60–6,01 |
| Kiểm tra sau khi sửa một ô | 1,31–1,39 | 0,87–0,88 |
| Kiểm tra và xuất 3 tệp Word | 145,33–147,03 | 148,40–173,11 |
| Đọc Excel 30 hồ sơ | 54,64–64,70 | 44,83–46,07 |
| Xuất Excel 30 hồ sơ | 97,37–97,92 | 92,08–95,59 |
| Bộ nhớ đỉnh trong cả lượt, MiB | 332,5–333,8 | 342,1–342,5 |

Tối ưu trực tiếp nhắm vào kiểm tra sau khi gõ. Phép đo dựng lại toàn bộ ghi nhận thêm khoảng 8 ms cho 120 ô. Khởi động và ghi Word có độ dao động lớn hơn ở bản sau, nên hai lượt này chưa đủ để quy mức chênh lệch đó cho một thay đổi mã nguồn cụ thể. Phép đo bộ nhớ gồm cả Word, Excel và các cửa sổ tạo trong cùng tiến trình.

Ba đầu ra mang cùng tên và cùng số lượng tệp trong mỗi lượt. 30 phần XML dưới `word/` có nội dung giống nhau qua bốn lần chạy, gồm phần thân, bảng, đầu trang, chân trang và styles. Kết quả này dựa trên mẫu tổng hợp, với các ca formatter và cấu trúc Word khác được bao phủ bởi bộ hồi quy.

## D. Ma trận kiểm thử

Bộ kiểm thử mã nguồn chạy 175 ca, với 175 đạt và 0 thất bại. Bảy ca Form Designer được chạy riêng ở mỗi mức DPI 100%, 125%, 150% và 200%.

| Nhóm | Phạm vi kiểm chứng |
| --- | --- |
| Field Registry, Form Designer, Form Renderer | Word runs, nhóm và bảng danh mục, ID và alias, nguồn lỗi, kho bố cục lỗi, khôi phục, kéo thả, undo/redo, trường chỉ đọc, số 0 đầu, ngày trống, xem trước theo vai trò và bố cục thực tế |
| Parser, formatter, validation, Word Export | Toàn bộ formatter hiện có trong bộ test Multi-Record, cú pháp sai, số âm, số 0, False, ngày nhuận, `default("…")`, quy tắc bắt buộc trên giá trị gốc và đối chiếu XML trước và sau |
| Template Studio và Multi-Record | Import và Edit Mode, run định dạng, chọn nguồn, yêu cầu từng vai trò, sửa lỗi từ cửa sổ kiểm tra lô, chống ghi nếu đổi mẫu hoặc nguồn trong lúc chạy |
| Hồ sơ, vụ việc, Excel/CSV | Tạo, sửa, tìm, xóa, ID hồ sơ, liên kết vụ việc, dữ liệu cũ, nhập có khóa định danh, Excel cập nhật, tệp khóa, hủy và lỗi ghi được mô phỏng |
| Backup, Qt, Portable | Sao lưu và phục hồi vào thư mục riêng, kiểm tra giao diện ở DPI 100%, 125%, 150% và 200%, kiểm tra Windows EXE, mở Designer, lưu và mở lại kho, xuất Word và Excel, di chuyển và nâng cấp Portable |

Các phép thử thao tác dùng dữ liệu tổng hợp. Thử nghiệm EXE thực thi với PATH chỉ còn thư mục Windows. Máy kiểm thử có Python cài sẵn nên điều đó chỉ xác nhận EXE dùng runtime đã đóng gói trong điều kiện PATH trên. Quy trình đóng gói dùng wheelhouse và mã nguồn phụ thuộc lưu cục bộ. Phép thử chuyển DOC, RTF và DOCM chạy theo bộ kiểm thử converter. Việc chuyển tệp thật bằng Microsoft Word hoặc LibreOffice phụ thuộc chương trình tương ứng trên máy sử dụng. Thử nghiệm lỗi hết dung lượng lúc thay tệp xác nhận JSON của hồ sơ và bố cục giữ nguyên, với tệp tạm được dọn. Thử nghiệm này mô phỏng lỗi ghi thay cho việc làm đầy ổ vật lý. Gián đoạn nguồn điện chưa được thử trên phần cứng.

## E. Thay đổi mã nguồn

- [Kho bố cục](../src/services/form_layout.py) và [Field Registry](../src/services/field_registry.py) kiểm tra lược đồ, bảo toàn bản lỗi và chỉ mục quy tắc kiểm tra.
- [Form Designer](../src/ui_pyside/form_designer.py), [Form Renderer](../src/ui_pyside/form_renderer.py), [màn hình hồ sơ](../src/ui_pyside/window.py) và [kiểm tra lô](../src/ui_pyside/export_dialog.py) nối lại thao tác sửa và hiển thị.
- [Chẩn đoán EXE](../src/diagnostics.py), [kiểm tra Portable](../scripts/check_portable.py) và [kiểm thử hồi quy](../tests/test_form_designer.py) xác nhận kho được đọc và ghi theo luồng sử dụng thực tế.
- [Phiên bản](../VERSION), [changelog](../CHANGELOG.md) và [hướng dẫn nâng cấp](RELEASE_GUIDE.md) đồng bộ phát hành. Các phiên bản dependency và lược đồ lưu trữ giữ theo bản hiện có.

## F. Cài mới và nâng cấp

Bản 1.9.1 dùng `Word_Support.exe`. Lần đầu, giải nén gói Windows x64 Portable vào thư mục có quyền ghi. Vào **Hồ sơ → Cấu hình trường nhập…** để mở Form Designer. Xem [hướng dẫn thao tác](FORM_DESIGNER.md).

Gói Portable có kích thước 35.051.417 byte. Gói cập nhật có kích thước 35.038.464 byte. Cả hai đã xác minh qua công cụ kiểm tra gói. Trung vị khởi động cửa sổ EXE là 0,557 giây qua ba lần chạy. Kiểm tra EXE thực tế đã đạt ở các nhóm Field Registry, Form Designer và cập nhật giữ nguyên kho. Bản phát hành, mã SHA-256, mã nguồn Qt tương ứng và log nằm trong `dist/Portable-1.9.1-20261228T164723Z-ipkrpogv`. [Kết quả kiểm tra EXE](../dist/Portable-1.9.1-20261228T164723Z-ipkrpogv/RUNTIME_TESTS.json)

Để nâng cấp, sao lưu kho, đóng ứng dụng cũ rồi giải nén `Application_Update.zip` vào một thư mục khác. Chạy EXE mới với `--workspace` trỏ vào kho cũ để dùng nguyên hồ sơ, biểu mẫu, cấu hình và bản sao lưu.

## G. Quay lui và khôi phục

1. Dùng `Dữ liệu → Tạo bản sao lưu…` trước khi chuyển phiên bản. Baseline cục bộ của đợt rà soát nằm trong `dist/stability-1.9.1-baseline`. Bản sao dữ liệu trong thư mục baseline dùng cho khôi phục cục bộ và được giữ riêng khỏi gói phát hành.
2. Khi cần quay lui, đóng bản mới, giữ bản sao của dữ liệu phát sinh và mở EXE cũ với kho cũ hoặc một kho đã khôi phục vào thư mục khác.
3. Nếu Field Registry lỗi, mở **Dữ liệu → Danh mục trường** để xem cảnh báo và dùng bản trước. Giữ `Templates/Các trường.docx` để đồng bộ lại.
4. Nếu bố cục lỗi, ứng dụng dùng bố cục mặc định. Chọn **Quản lý → Khôi phục kho cấu hình trước…** trong Form Designer để nạp `layouts.json.bak`. Ứng dụng giữ tệp chính bị lỗi dưới tên `layouts.invalid.json` khi thay thế thành công. Khi cần khôi phục cùng hồ sơ và mẫu, dùng **Dữ liệu → Khôi phục từ bản sao…**.
