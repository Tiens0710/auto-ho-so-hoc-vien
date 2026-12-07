# MTPC


Ứng dụng có hai mục trong cùng cửa sổ. **Hồ sơ lớp học** nhập Excel và xuất hồ sơ CME theo mẫu trường. **AIVANBAN** nhập Excel, kiểm tra danh sách và xuất hồ sơ đào tạo nghề dưới dạng PDF/ZIP.

AIVANBAN chạy trực tiếp bằng C# và WPF. ClosedXML đọc Excel, MigraDoc dựng bản nháp PDF và Windows hiển thị PDF ngay trong app. Bản desktop giữ danh mục 18 mẫu theo trình độ. AIVANBAN nhớ trình độ và nhóm mẫu đã chọn trên máy. Khi Excel hợp lệ, bạn có thể chọn Xuất cả bộ ZIP hoặc chỉ xuất các mẫu đang chọn. Khi có lỗi, app mở thẳng tab Kiểm tra dữ liệu. Bố cục là bản dựng tham khảo để đối chiếu với mẫu được đơn vị phê duyệt. Phần quản trị và tra cứu chứng chỉ thuộc dự án web riêng.
## Chạy app

Trong mục **Hồ sơ lớp học**, chọn **Tải mẫu Excel** để tải file ba sheet Thông tin lớp, Học viên và Hội đồng, với các mặc định của trường. Mở Excel thông tin lớp, rồi chọn **Nhập danh sách học viên** trong app để lấy danh sách có sẵn. App cũng đọc được các mẫu cũ.

Mở `publish/MTPC/CmeDesktop.exe` trên Windows x64. Đây là bản EXE tự chứa; các mẫu Word/Excel đã được đóng gói bên trong, có thể mang riêng tệp EXE để chạy.

1. Chọn **Tải mẫu Excel**.
2. Điền ba sheet **Thông tin lớp**, **Học viên** và **Hội đồng**. Bảng số văn bản nằm bên phải sheet **Thông tin lớp**, tại cột F và G.
3. Nhập Excel vào app. Có thể nhập hoặc chỉnh số và ngày ban hành ngay trong tab **Số văn bản** trước khi xuất. Kiểm tra tab **Cần bổ sung** và chọn văn bản muốn xuất.
4. Chọn **Xuất hồ sơ** và thư mục lưu. App tạo thư mục mới và chia đầu vào, đầu ra.

Trong sheet Hội đồng, điền **Tuyển sinh** hoặc **Thi** ở cột Hội đồng. Giữ mã biểu mẫu ở cột D của sheet Thông tin lớp. Số văn bản có thể nhập riêng phần số hoặc nhập đủ số và ký hiệu. Nếu có nhiều căn cứ pháp lý cho một văn bản, nhập mỗi căn cứ trên một dòng trong cùng ô. Ngày dùng dạng **dd/MM/yyyy**, giờ họp có thể ghi thành câu như **10 giờ 00 phút ngày 06/11/2026**.

Mẫu dùng thông tin của trường. Nếu ô căn cứ pháp lý trong Excel để trống, Word giữ các căn cứ có sẵn trong mẫu. Phụ lục công nhận chỉ đưa vào học viên có kết quả **Đạt**. Bản dự thảo để chỗ điền khi dữ liệu chưa đủ.

## Chấm trắc nghiệm

Trong mục **Chấm trắc nghiệm**, tải **Phiếu PDF** và in A4 dọc ở kích thước thực (100%). Tải **Mẫu Excel**, nhập mã đề và chuỗi đáp án A–D theo số câu trên phiếu trên sheet **Đáp án**. Có thể thêm số báo danh và họ tên ở sheet **Học viên** để ghép tên vào bảng điểm.

Chọn **Nạp đáp án** một lần cho phiên chấm, rồi chọn hoặc kéo nhiều ảnh phiếu vào cửa sổ. Ảnh cần thấy rõ cả bốn mốc ở góc. Ứng dụng ưu tiên bốn mốc góc để xoay và nắn ảnh về chiều đọc. Nếu thiếu mốc góc, ứng dụng thử đối chiếu các mốc bên trong phiếu. Số báo danh, mã đề và đáp án được đọc trên ảnh đã căn. Điểm được quy đổi theo số câu đúng trên tổng số câu của phiếu về thang 10. Các mục có dấu ? cần đối chiếu ảnh. Sửa dữ liệu trong khung **Kiểm tra phiếu**, chọn **Lưu và chấm lại**, rồi xuất Excel. Excel chỉ gồm các bài đã chấm.

Mẫu phiếu 80 câu gồm [phiếu PDF](Samples/OMR/Phieu-tra-loi-trac-nghiem-MTPC-80-cau.pdf) và [mẫu Excel đáp án](Samples/OMR/Mau-dap-an-MTPC-80-cau.xlsx). Ứng dụng nhận diện cả hai mẫu phiếu MTPC. Mỗi mã đề phải có đáp án khớp số câu của phiếu.

## Biên dịch

Dùng SDK .NET 10 trên Windows x64. Repo chứa mã nguồn. Để xuất hồ sơ theo mẫu nội bộ, chuẩn bị thư mục Templates trong dự án trước khi đóng gói; các mẫu sẽ được nhúng vào EXE. Với bộ hồ sơ Tăng huyết áp đã được chuẩn hóa của trường, chạy lệnh sau từ thư mục dự án bằng Python có cài lxml.

```powershell
python tools/prepare_templates.py "C:\duong-dan\01_Tang_huyet_ap"
```

Lệnh tạo các mẫu cục bộ trong Templates. Git bỏ qua thư mục này và thư mục publish.

```powershell
dotnet publish -c Release -r win-x64 --self-contained -o publish/MTPC
```

Giao diện WPF nằm trong MainWindow.xaml. CourseWorkbook.cs đọc Excel bằng ClosedXML. ExportService.cs xuất từ các bản sao mẫu Word và Excel bằng Open XML SDK.
