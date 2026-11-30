# Hồ sơ lớp học


Ứng dụng có hai mục trong cùng cửa sổ. **Hồ sơ CME** nhập Excel và xuất Word/Excel theo mẫu trường. **AIVANBAN** giữ quy trình hồ sơ đào tạo nghề, gồm nhập Excel, kiểm tra danh sách và xuất PDF/ZIP.

Để đóng gói cả hai mục, chuẩn bị bản desktop AIVANBAN cùng cấp với dự án này và tạo các thư mục web, php bằng script Prepare-Web.ps1 của dự án đó. Nếu đặt bản AIVANBAN ở vị trí khác, truyền đường dẫn qua tham số MSBuild AivanbanPackageRoot. Bản đóng gói gộp cần Microsoft Edge WebView2 Runtime để mở AIVANBAN.
## Chạy app

Mở `publish/CmeDesktop.exe` trên Windows x64. Giữ thư mục `publish` nguyên vẹn vì app đọc các mẫu trong thư mục `Templates` nằm cạnh tệp chạy.

1. Chọn **Tải Excel mẫu**, hoặc mở `publish/Mau_nhap_ho_so_CME.xlsx`.
2. Điền bốn sheet **Thông tin lớp**, **Học viên**, **Hội đồng** và **Số văn bản**. Có thể nhập ngay file danh sách học viên như CME24.10.xlsx rồi bổ sung các sheet còn lại theo mẫu.
3. Nhập Excel vào app, kiểm tra tab **Cần bổ sung** và chọn văn bản muốn xuất.
4. Chọn **Xuất hồ sơ** và thư mục lưu. App tạo thư mục mới và chia đầu vào, đầu ra.

Trong sheet Hội đồng, điền **Tuyển sinh** hoặc **Thi** ở cột Hội đồng. Trong sheet Số văn bản, giữ mã biểu mẫu ở cột A. Số văn bản có thể nhập riêng phần số hoặc nhập đủ số và ký hiệu. Nếu có nhiều căn cứ pháp lý cho một văn bản, nhập mỗi căn cứ trên một dòng trong cùng ô. Ngày dùng dạng **dd/MM/yyyy**, giờ họp có thể ghi thành câu như **10 giờ 00 phút ngày 06/11/2026**.

Mẫu dùng thông tin của trường. Kết quả xét hoàn thành, số văn bản, căn cứ pháp lý và thông tin cá nhân lấy từ dữ liệu đã nhập. Phụ lục công nhận chỉ đưa vào học viên có kết quả **Đạt**. Bản dự thảo để chỗ điền khi dữ liệu chưa đủ.

## Biên dịch

Dùng SDK .NET 10 trên Windows x64. Repo chứa mã nguồn. Để xuất hồ sơ theo mẫu nội bộ, chuẩn bị thư mục Templates trên máy trước khi đóng gói. Với bộ hồ sơ Tăng huyết áp đã được chuẩn hóa của trường, chạy lệnh sau từ thư mục dự án bằng Python có cài lxml.

```powershell
python tools/prepare_templates.py "C:\duong-dan\01_Tang_huyet_ap"
```

Lệnh tạo các mẫu cục bộ trong Templates. Git bỏ qua thư mục này và thư mục publish.

```powershell
dotnet publish -c Release -r win-x64 --self-contained -o publish
```

Giao diện WPF nằm trong MainWindow.xaml. CourseWorkbook.cs đọc Excel bằng ClosedXML. ExportService.cs xuất từ các bản sao mẫu Word và Excel bằng Open XML SDK.