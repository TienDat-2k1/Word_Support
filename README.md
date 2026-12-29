# Word Support

Word Support quản lý hồ sơ, nhập Excel/CSV, xuất toàn bộ kho ra Excel và tạo tài liệu Word từ biểu mẫu trên Windows. Hồ sơ và biểu mẫu được xử lý cục bộ. Bản Portable chạy trực tiếp từ thư mục đã giải nén, kể cả khi máy ngắt Internet.

## 1. Cài đặt và mở ứng dụng

**Windows Portable x64.** Giải nén toàn bộ gói `Word_Support_vX.Y.Z_Windows_x64_Portable.zip` vào nơi có quyền ghi. Mở `Word_Support.exe` và giữ `_internal` cạnh EXE. Ứng dụng chạy ngoại tuyến và đã có Python trong gói. Xem [hướng dẫn Portable](docs/RELEASE_GUIDE.md).

**Chạy từ mã nguồn.** Cài CPython 3.15 x64 trên Windows. Mở PowerShell trong thư mục có `main.py` và chạy những lệnh sau.

```powershell
py -3.15 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --no-index --find-links dist/.portable-wheelhouse --only-binary=:all: --no-deps -r requirements.txt
.\.venv\Scripts\python.exe -m pip check
.\.venv\Scripts\python.exe main.py
```

Chuẩn bị trước các wheel trong `requirements.txt` tại `dist/.portable-wheelhouse` hoặc thay bằng đường dẫn tới kho wheel cục bộ. Từ lần sau, chạy lệnh cuối để mở ứng dụng. Word Support tự tạo tệp `.docx` và `.xlsx`. Để mở hoặc chỉnh sửa chúng, dùng trình soạn thảo cục bộ của Windows. Khi thêm mẫu `.doc` cũ, ứng dụng dùng LibreOffice hoặc Microsoft Word đã cài để chuyển sang `.docx`. Hãy kiểm tra lại bố cục sau khi chuyển.

## 2. Thêm biểu mẫu Word

1. Chuẩn bị tệp Word với các thẻ đặt ở vị trí muốn điền, ví dụ `<<Họ và tên>>`, `<<Địa chỉ>>` và `<<Ngày sinh>>`. Đặt trọn mỗi thẻ trong cùng một đoạn văn hoặc ô bảng.
2. Chọn **Biểu mẫu → Thêm biểu mẫu… → Thêm biểu mẫu trực tiếp**, chọn tệp Word rồi chọn nhóm hoặc nhập đường dẫn như `Nghiệp vụ/Tiếp nhận`. Có thể để trống nhóm để lưu mẫu ở thư mục chính.
3. Tick các mẫu muốn dùng để hiện trường tương ứng trong **Thông tin hồ sơ**. Tick một thư mục để chọn toàn bộ mẫu bên trong. Dấu chọn một phần cho biết thư mục còn mẫu chưa được chọn.

Bấm đúp vào **tên tệp** để mở mẫu. Có thể thêm, sửa, đổi tên, di chuyển hoặc xóa DOCX trực tiếp trong cây thư mục `Templates`, rồi nhấn **F5** để cập nhật. Trên bản Portable, thư mục này nằm cạnh EXE. Tên giống nhau ở các thư mục khác nhau được phân biệt theo đường dẫn tương đối. Khi xác nhận **Xóa mẫu…**, ứng dụng chuyển mẫu vào `Backups/Deleted Templates` để có thể lấy lại.

Khi chép tệp Word 97–2003 (`.doc`) vào `Templates`, nhấn **F5** để xem số mẫu chờ chuẩn hóa ở thanh dưới cùng. Chọn **Biểu mẫu → Đồng bộ sang Docx** để chuyển cả lô. Ứng dụng tạo bản DOCX cùng tên trong cùng thư mục, giữ tệp DOC nguồn và bỏ qua mẫu đã có bản DOCX. Máy cần Microsoft Word hoặc LibreOffice để chuyển đổi. Sau khi đồng bộ, kiểm tra định dạng và dùng Template Studio nếu mẫu cần gắn thẻ.

Trong menu **Biểu mẫu**, chọn **Kiểm tra biểu mẫu đang chọn…** hoặc **Kiểm tra toàn bộ biểu mẫu…**. Lọc **Mẫu có lỗi cấu trúc** để tìm mẫu lỗi hoặc tệp không đọc được. Rê chuột lên chấm màu trong cột **Kiểm tra** để xem trạng thái và số lượng. Bấm đúp để xem thẻ, đoạn chứa lỗi, vị trí và đề xuất sửa. Từ hộp thoại, có thể sao chép báo cáo, mở thư mục chứa mẫu, mở tệp bằng Microsoft Word hoặc kiểm tra lại sau khi lưu.

Thẻ có thể nằm trong thân tài liệu, bảng, đầu trang hoặc chân trang. Nếu thẻ nằm trong hộp chữ, chú thích hoặc vùng theo dõi thay đổi, hãy chuyển thẻ vào phần nội dung được hỗ trợ. Mở **Biểu mẫu → Cú pháp và định dạng placeholder…** để xem ví dụ hoặc đọc [cú pháp và bảng chuyển đổi](docs/PLACEHOLDERS.md).

Word Support 2.0 yêu cầu cú pháp `<<Tên trường>>`. Nếu mẫu còn thẻ ngoặc nhọn, mở tài liệu trong Word và sửa dấu mở, dấu đóng theo vị trí báo lỗi. [Hướng dẫn cú pháp](docs/PLACEHOLDERS.md)

### Tạo biểu mẫu bằng Template Studio

Chọn **Biểu mẫu → Thêm biểu mẫu… → Chuẩn hóa bằng Template Studio**. Mở tài liệu Word, dán danh sách trường, phân tích và xác nhận các vị trí cần điền. Studio lưu bản sao vào nhóm biểu mẫu đã chọn. DOCX và DOTX chạy offline bằng thư viện có sẵn. Để chuyển DOC, RTF hoặc DOCM, Studio dùng Microsoft Word hoặc LibreOffice đã cài trên máy. Xem [hướng dẫn, ảnh giao diện và tệp minh họa](docs/template-studio/README.md).

## 3. Tạo hồ sơ và xuất tài liệu

1. Bấm **Hồ sơ mới** hoặc `Ctrl+N`. Đặt tên hồ sơ, điền các trường rồi chọn **Hồ sơ → Lưu hồ sơ** hoặc nhấn `Ctrl+S`. Ngày hợp lệ như `25012001` tự hiển thị thành `25/01/2001`. Dùng `Ctrl+O` để tìm hồ sơ cũ bằng tên có dấu hoặc không dấu. Mở **Giao diện → Hiện chi tiết hồ sơ** để xem mã hồ sơ, tiến độ nhập, thứ tự trường và vụ tham gia.
2. Kiểm tra các mẫu đã tick và bấm **Xuất Word…**. Khi có lỗi mẫu, chọn **Bỏ qua mẫu lỗi** để xuất các mẫu còn lại hoặc **Quay lại chỉnh sửa**. Kiểm tra các trường còn trống, rồi chọn thư mục lưu.
3. **Kết quả xuất Word** hiển thị tên tệp đã tạo và các trường còn thiếu của từng mẫu. Chọn một dòng để xem đường dẫn đầy đủ và dùng **Mở tệp đã xuất** hoặc **Mở thư mục**.

Nếu một mẫu bị lỗi, sửa mẫu rồi chọn **Thử lại mẫu lỗi đã chọn** hoặc **Thử lại tất cả mẫu lỗi**. Nếu đã bấm **Dừng sau tệp hiện tại**, dùng **Tiếp tục mẫu chưa xuất** để hoàn thành phần còn lại. Các lượt này dùng dữ liệu hồ sơ và thư mục xuất của lô hiện tại. Muốn đổi dữ liệu, đóng bảng kết quả và bắt đầu lượt xuất mới.

Với mẫu có thẻ như `<<record1.Họ và tên>>` và `<<record2.Họ và tên>>`, bấm **Chọn nguồn và xuất Word…** để gán từng vị trí cho một hồ sơ đã lưu. Xem [hướng dẫn Multi-Record Merge và biểu mẫu mẫu](docs/multi-record/README.md).

### Danh mục trường Word và cấu hình nhập

Mở **Dữ liệu → Danh mục trường** để kiểm tra trạng thái hoặc mở `Templates/Các trường.docx`. Kho cũ chỉ có `Fields.docx` tiếp tục dùng được. Khi có cả hai tệp, ứng dụng đọc `Các trường.docx`. Khai báo mỗi trường trên một dòng, trong danh sách Word hoặc bằng thẻ `<<Tên trường>>`. Dùng Heading để phân nhóm. Word Support tự đọc lại sau khi lưu. Khi đổi tên, dùng **Xem thay đổi** để gắn tên mới với trường cũ và giữ mã định danh. Danh mục dùng chung cho Template Studio, cấu hình trường nhập, kiểm tra biểu mẫu và Excel mẫu. Xem [hướng dẫn Field Registry](docs/FIELD_REGISTRY.md).

Chọn **Hồ sơ → Cấu hình trường nhập…** để mở Form Designer. Tích trường ở bên trái, kéo thả và chỉnh kiểu nhập ở bảng bên phải. Mở bánh răng để chỉnh thuộc tính hoặc dùng **Xem trước** để nhập thử. Bật **Quản lý → Dùng cho phạm vi này** rồi **Lưu cấu hình** để áp dụng vào màn hình hồ sơ. Các bố cục đã lưu đi cùng bản sao lưu. Xem [hướng dẫn Form Designer](docs/FORM_DESIGNER.md).

### Trường cần hoàn tất

1. Bấm tên tệp trong ngăn **Biểu mẫu Word**, rồi chọn **Biểu mẫu → Trường bắt buộc của mẫu…**. Đánh dấu **Bắt buộc**, chọn điều kiện và nhập tham số nếu có. Ví dụ, chọn **Chỉ chứa chữ số**, nhập `12` cho CCCD rồi bấm **Lưu cấu hình**. Nút **Dùng gợi ý** điền điều kiện gợi ý khi bạn chọn.
2. Bỏ đánh dấu **Bắt buộc** để tạm tắt kiểm tra và giữ thiết lập. Khi chọn nhiều mẫu, xem lỗi và xung đột ngay dưới ô nhập. Các thông báo ghi tên mẫu liên quan.
3. Mở **Hồ sơ → Cần hoàn tất**, chọn một lỗi rồi bấm **Đi tới ô nhập**. Khi xuất một lô có cả mẫu lỗi và mẫu hợp lệ, chọn **Bỏ qua mẫu lỗi** để xuất phần hợp lệ. Có thể lưu hồ sơ đang nhập dở bất cứ lúc nào.

Nếu đã xóa một thẻ khỏi mẫu, mở lại bảng cấu hình để xem và bỏ cấu hình cũ, hoặc thêm lại thẻ vào Word. Thiết lập thuộc về đường dẫn tương đối của từng mẫu và đi cùng bản sao lưu. [Quy tắc kiểm tra và nghiệm thu](docs/VALIDATION_QA.md)

### Bộ biểu mẫu theo quy trình

1. Tick những mẫu thường dùng chung. Trong ngăn **Biểu mẫu Word**, bấm **Bộ mẫu → Tạo bộ…** và nhập tên quy trình, ví dụ **Tiếp nhận hồ sơ**. Trong cửa sổ này có thể thêm mẫu hoặc bỏ mẫu khỏi bộ.
2. Chọn mẫu trong danh sách và dùng **Lên** hoặc **Xuống** để đặt thứ tự. Ứng dụng xuất từ trên xuống. Bấm **Lưu bộ**.
3. Lần sau, chọn tên bộ trong danh sách thả xuống của ngăn **Biểu mẫu Word**. Các mẫu được tick tự động. Bấm **Xuất Word…** để xuất theo thứ tự đã lưu.

Dùng **Bộ mẫu → Sửa bộ đang chọn…** để đổi tên, thay mẫu hoặc sắp xếp lại. Khi tạo hoặc sửa bộ, nhập tên mẫu hoặc tên nhóm vào ô tìm kiếm để lọc danh sách mẫu có thể thêm. Có thể gõ tiếng Việt có dấu hoặc không dấu. **Xóa bộ đang chọn…** chỉ xóa cấu hình bộ. **Chọn mẫu thủ công** cho phép tự tích từng tệp Word cần xuất. Nếu đổi ô tick sau khi chọn một bộ, ứng dụng chuyển sang chế độ này và giữ bộ đã lưu. Các mẫu có tên **nhận dạng**, như **Biên bản nhận dạng người**, là các tệp Word có thể chọn riêng hoặc đưa vào bộ.

### Kiểm tra cả lô trước khi xuất

Bấm **Xuất Word** để xem trạng thái của từng mẫu đã chọn. Chọn một dòng vấn đề để mở biểu mẫu tại vị trí lỗi, sửa trường hồ sơ hoặc chọn lại nguồn cho vai trò tương ứng. Ứng dụng kiểm tra lại các mẫu bị ảnh hưởng sau khi sửa. Nếu đã chỉnh tệp từ Word, dùng **Kiểm tra lại mẫu đang chọn**.

Bấm **Xuất … mẫu đã đạt** để ghi các mẫu có thể xuất. Muốn xuất mẫu còn ô tùy chọn trống, bật **Cho phép để trống trường tùy chọn**. Các mẫu bị bỏ qua được ghi kèm lý do trong kết quả.

### Lưu phiên soạn hồ sơ

1. Chọn các biểu mẫu theo thứ tự cần xuất. Nếu đang nhập thông tin chung, lưu hồ sơ hiện tại.
2. Mở **Hồ sơ → Phiên soạn hồ sơ → Lưu phiên…**. Với mẫu nhiều hồ sơ, chọn nguồn cho từng vai trò rồi bấm **Lưu phiên**. Có thể để trống vai trò cần bổ sung sau.
3. Dùng **Mở phiên đã lưu…** để tiếp tục và **Xuất Word** để kiểm tra các vai trò trước khi ghi tài liệu. Nếu một mẫu đã đổi nội dung, hãy kiểm tra lại và chọn nguồn cho mẫu đó.

Mỗi kho giữ một phiên gần nhất. Phiên lưu tham chiếu theo ID hồ sơ, nên khi mở lại sẽ dùng dữ liệu hồ sơ hiện có. Bản sao lưu dữ liệu chứa phiên đã lưu. **Đóng phiên** ngừng dùng thứ tự và vai trò của phiên trong cửa sổ đang mở.

Trong chi tiết kết quả xuất Word, mã SHA-256 xác định nội dung tệp mẫu đã dùng. Để đối chiếu với mẫu cũ, mở mẫu trong Template Studio, chọn **Khôi phục phiên bản** và xem mã của bản sao trước khi xác nhận.

## 4. Nhập nhiều hồ sơ từ Excel hoặc CSV

1. Thêm ít nhất một biểu mẫu có trường cần nhập. Chọn **Hồ sơ → Tạo tệp Excel mẫu…** nếu cần bảng với các tiêu đề sẵn. Nếu dùng Excel, đặt dữ liệu trên trang tính đầu tiên và đặt cột mã có số 0 ở đầu ở định dạng **Văn bản**.
2. Chọn **Nhập Excel/CSV…** hoặc `Ctrl+I`, rồi chọn tệp.
3. Kiểm tra cách ghép cột. Trong bản xem trước, dùng **Đối chiếu theo** để chọn cột mã hoặc giữ **Tên hồ sơ** và chọn cách xử lý trùng tên. Bảng cho biết từng dòng sẽ thêm mới, cập nhật hay cần xử lý. Khi nhiều hồ sơ khớp mã, chọn dòng rồi bấm **Chọn hồ sơ khớp…**.
4. Xác nhận số dòng cần áp dụng. Ứng dụng tạo bản sao JSON trước khi ghi. Nếu bảng vượt phạm vi xem trước, chia tệp hoặc xác nhận chỉ nhập phần đã xem.

Mỗi lượt đọc tối đa **5.000 dòng dữ liệu** và **256 cột**. Excel quét tối đa 20.000 dòng vật lý trên trang tính đầu tiên. CSV tối đa 16 MiB. Nếu ứng dụng báo dữ liệu đã thay đổi sau khi xem trước, mở lại và kiểm tra lại lô nhập trước khi xác nhận.

Mã được so khớp theo đúng ký tự, kể cả số 0 ở đầu. Excel có thể lưu mã dạng văn bản hoặc hiển thị số bằng mẫu định dạng toàn số 0 như `0000`. Với ô số không có mẫu định dạng đó, mã trống hoặc mã xuất hiện ở nhiều dòng đang chọn, sửa dữ liệu hay bỏ chọn dòng trước khi xác nhận. Mã mới trùng tên hồ sơ được thêm với tên có hậu tố, còn cập nhật theo mã giữ tên của hồ sơ hiện có.

### Xuất các chỉnh sửa về Excel

1. Mở hồ sơ cần điền rồi chọn **Hồ sơ → Xuất cập nhật Excel…**. Chọn tệp `.xlsx`, trang tính và dòng tiêu đề. Nếu hồ sơ có tệp liên kết còn truy cập được, ứng dụng điền sẵn tệp và trang tính đó.
2. Kiểm tra các cột đã ghép rồi bấm **Tiếp tục**. Word Support ưu tiên cách ghép đã lưu từ những lần xuất trước và lần nhập tệp liên kết. Các cột còn lại được ghép theo tiêu đề. Bạn có thể sửa cách ghép hoặc bỏ qua cột. Khi xuất bản sao, cách ghép cũng được lưu cho bản sao đó.
3. Ứng dụng tìm dòng theo mã hồ sơ. Nếu chỉ tìm được theo tên hoặc có nhiều dòng trùng mã, chọn dòng trong danh sách. Nếu chưa khớp dòng nào, chọn một dòng có sẵn hoặc **Thêm dòng mới**.
4. Xem trước các ô thay đổi rồi bấm **Cập nhật tệp gốc** để ghi trực tiếp vào bảng đã chọn. Dùng **Xuất bản sao…** nếu cần một tệp riêng.

Word Support giữ định dạng của ô Excel và ghi ngày, giờ, số tiền hoặc phần trăm theo kiểu dữ liệu tương ứng. Dòng mới ưu tiên định dạng đặt sẵn, sau đó lấy định dạng theo dòng dữ liệu liền trước hoặc theo cột. Mã và CCCD giữ số 0 đầu. Trường trống trong hồ sơ giữ nguyên giá trị Excel. Ô không thể chuyển theo định dạng đích, ô công thức, ô gộp không chứa giá trị và ô bị khóa được báo trong bản xem trước. Nếu tệp thay đổi trong lúc xem trước, mở lại tệp để đối chiếu. Với bảng có dòng tổng cộng hoặc cột tính toán, hãy thêm dòng trong Excel rồi dùng Word Support để cập nhật dòng vừa thêm.

### Xuất toàn bộ kho ra Excel

Chọn **Hồ sơ → Xuất toàn bộ hồ sơ ra Excel…** rồi chọn tệp `WordSupport_HoSo_YYYYMMDD_HHmmss.xlsx` hoặc nhập tên khác. Mỗi dòng là một hồ sơ đã lưu trong kho. Bộ lọc, biểu mẫu đang chọn và dữ liệu đang gõ dở không ảnh hưởng đến kết quả. Cửa sổ kết quả có số hồ sơ, số trường, nút mở tệp và mở thư mục chứa tệp.

Excel có hàng tiêu đề cố định, bộ lọc và ô văn bản hỗ trợ xuống dòng. Nếu dữ liệu vượt giới hạn của một ô hoặc một trang tính, ứng dụng báo lỗi và giữ tệp đích hiện có. Để nhập lại, dùng chức năng ghép cột và bỏ qua cột STT. Màn hình nhập hiện có giới hạn 5.000 hồ sơ và 256 cột mỗi lượt.

## 5. Sao lưu, khôi phục và nâng cấp

1. Lưu hồ sơ đang sửa. Vào **Dữ liệu → Tạo bản sao lưu…** và lưu tệp `.wsbackup` ở nơi có quyền truy cập phù hợp. Bản sao chứa hồ sơ, thiết lập ghép cột, bộ biểu mẫu, trường bắt buộc, lựa chọn và biểu mẫu Word. Giữ riêng các tệp nhập và tài liệu đã xuất.
2. Khi cần khôi phục, chọn **Dữ liệu → Khôi phục từ bản sao…**. Chọn tệp, kiểm tra số hồ sơ và mẫu trên màn hình xem trước rồi xác nhận một thư mục mới.
3. Mở dữ liệu vừa khôi phục bằng đường dẫn thư mục đó. Thay đường dẫn trong lệnh dưới đây bằng thư mục bạn đã chọn.

```powershell
.\.venv\Scripts\python.exe main.py --workspace 'C:\DuLieuRieng\WordSupport-PhucHoi'
```

Bản Portable mặc định dùng thư mục chứa EXE. Bản chạy từ mã nguồn dùng thư mục dự án nếu có kho hồ sơ hoặc mẫu, và dùng `%LOCALAPPDATA%\WordSupport` nếu chưa có kho. Cả hai hỗ trợ `--workspace` với mức ưu tiên cao hơn biến môi trường `WORD_SUPPORT_HOME`. Nếu từng dùng bản thử PySide6, có thể mở kho cũ bằng lệnh sau.

```powershell
.\.venv\Scripts\python.exe main.py --workspace "$env:LOCALAPPDATA\WordSupport-PySide6"
```

Trước khi nâng cấp, tạo bản sao lưu rồi giải nén bản mới vào thư mục riêng. Mở bản mới với dữ liệu đã khôi phục để đối chiếu số hồ sơ, số mẫu và thử xuất một tài liệu trước khi chuyển sang dữ liệu đang dùng. Giữ lại gói cũ và bản sao để quay lui khi cần.

## 6. Giao diện và phím tắt

Chọn **Giao diện → Sáng**, **Tối** hoặc **Theo hệ thống**. Lựa chọn có hiệu lực ngay và được lưu cho lần mở sau. Có thể ẩn hoặc hiện ngăn **Biểu mẫu Word** từ menu **Biểu mẫu**.

Trong ngăn **Hồ sơ đã lưu**, tìm theo tên có dấu hoặc không dấu, lọc theo liên kết Excel và chọn thứ tự đã lưu, A–Z hoặc Z–A. Ngăn **Biểu mẫu Word** hỗ trợ tìm theo tên hoặc nhóm và lọc theo trạng thái. Khi mở ứng dụng, tất cả mẫu bắt đầu ở trạng thái bỏ tick. Bấm **Thu gọn tất cả** để đóng các nhóm mà vẫn giữ các mẫu đã tick. **Chọn tất cả** chọn các mẫu khớp bộ lọc. **Bỏ chọn** xóa toàn bộ dấu tick, kể cả ở các mẫu đang ẩn. **Xuất Word** dùng mọi mẫu đã tick.

Khi thêm hoặc xuất nhiều mẫu, **Dừng sau tệp hiện tại** giữ các tệp đã hoàn tất. Trong lúc sao lưu, khôi phục hoặc tạo tệp Excel cập nhật, **Hủy** có hiệu lực trước khi ghi kết quả vào đích.

| Phím | Thao tác |
| --- | --- |
| `Ctrl+O` | Tìm hồ sơ. Nhấn `↓` để vào danh sách và `Enter` để mở. |
| `Ctrl+N` / `Ctrl+S` | Tạo hoặc lưu hồ sơ. |
| `Ctrl+I` / `Ctrl+E` | Nhập Excel/CSV hoặc xuất Word. |
| `F6` / `Shift+F6` | Chuyển giữa danh sách hồ sơ, ô nhập và mẫu Word. |
| `Space` | Bật hoặc tắt ô tick đang chọn. |
| `Ctrl+Enter` | Xác nhận trong hộp thoại ghép cột hoặc xem trước lô nhập. |

Khi cần chẩn đoán, chạy `.\Word_Support.exe --verbose` và xem `Logs/Word_Support.log`. Bản chạy từ mã nguồn hỗ trợ `main.py --verbose` để in các thông tin này trên cửa sổ lệnh. Đo hiệu năng bằng dữ liệu tổng hợp với `.\.venv\Scripts\python.exe -B -X utf8 -m scripts.benchmark_performance`.

## Kiểm tra gói tải về

Đặt ZIP và tệp `.sha256` từ cùng nguồn phát hành trong một thư mục. Ví dụ dưới đây dùng bản 1.3.0.

```powershell
$package = Get-Item -LiteralPath '.\Word_Support_v1.3.0_Windows_x64_Portable.zip'
$expected = (Get-Content -LiteralPath ($package.FullName + '.sha256') -Raw).Split(' ')[0]
$actual = (Get-FileHash -LiteralPath $package.FullName -Algorithm SHA256).Hash
if ($actual -ne $expected) { throw 'SHA-256 không khớp. Hãy tải lại gói.' }
Expand-Archive -LiteralPath $package.FullName -DestinationPath '.\WordSupport-1.3.0'
```

Gói phát hành chứa ứng dụng, kho mẫu trống và hướng dẫn. Hồ sơ và biểu mẫu nghiệp vụ được bàn giao riêng. Xem [hướng dẫn build](docs/BUILD_GUIDE.md) và [ghi chú phát hành](CHANGELOG.md).

Xem [báo cáo giao diện và hiệu năng](docs/FLUENT_UI_QA.md) và [hướng dẫn nâng cấp Portable](docs/RELEASE_GUIDE.md#sao-lưu-nâng-cấp-và-quay-lui).
