# AcroXml

AcroXml xuất một hoặc nhiều PDF thành XML 1.0 bằng bộ chuyển đổi của Adobe Acrobat trên Windows. Bạn có thể kéo thả tệp hoặc gọi chương trình từ dòng lệnh.

**[Tải AcroXml.zip](https://github.com/phinguyen-bit/AcroXml/releases/latest/download/AcroXml.zip)** · [Tải riêng AcroXml.exe](https://github.com/phinguyen-bit/AcroXml/releases/latest/download/AcroXml.exe) · [Hướng dẫn chi tiết](HUONG_DAN.txt)

## Yêu cầu

- Windows 64 bit có .NET Framework 4.8.
- Adobe Acrobat đã kích hoạt tính năng xuất XML 1.0. Adobe Reader không đủ để chạy công cụ này.

AcroXml gọi Acrobat qua COM với mã chuyển đổi `com.adobe.acrobat.xml-1-00`. Gói tải về không bao gồm Adobe Acrobat.

## Xuất PDF

1. Giải nén ZIP vào thư mục cục bộ có quyền ghi.
2. Nhấp đúp `AcroXml.exe` để chọn PDF hoặc kéo thả các tệp lên EXE.
3. Mở thư mục `XML_Output` cạnh EXE. Ví dụ, `A.pdf` tạo ra `XML_Output\A\A.xml`.

Lần xuất tiếp theo tạo thư mục `A (2)` để giữ nguyên kết quả cũ. Nếu có thư mục `images`, hãy di chuyển thư mục này cùng tệp XML.

Khi Acrobat đã mở một PDF cùng tên, AcroXml bỏ qua tệp đó và báo lỗi, kể cả khi hai đường dẫn khác nhau. AcroXml dùng `AVDoc` để quản lý từng lượt xuất và chỉ yêu cầu đóng tài liệu mà lượt xuất vừa mở.

## Gọi từ Command Prompt

```bat
start "" /wait AcroXml.exe --silent --out "C:\XML" "C:\PDF\A.pdf" "C:\PDF\B.pdf"
echo %ERRORLEVEL%
```

`--out` chỉ nhận thư mục cục bộ. `--silent` tắt thông báo của AcroXml. Acrobat vẫn có thể yêu cầu xác nhận. Khi chuyển hướng, stdout trả về đường dẫn của từng XML đã xuất và stderr ghi lỗi theo UTF-8.

| Mã thoát | Ý nghĩa |
| --- | --- |
| 0 | Thành công |
| 1 | Có tệp không xuất được |
| 2 | Thiếu tham số |

## Biên dịch và kiểm tra

Chạy trong PowerShell 7 từ thư mục mã nguồn. Thay đường dẫn ví dụ bằng một PDF bạn có quyền sử dụng.

```powershell
.\build.ps1
.\verify.ps1 -Pdf "C:\PDF\A.pdf"
```

Tập lệnh kiểm tra xuất hai lần, so sánh nội dung XML, kiểm tra liên kết ảnh và xác nhận mã băm PDF gốc không đổi. Sau mỗi lần xuất, tập lệnh kiểm tra xem Acrobat còn hiển thị hộp Progress mới hay không.

Kết quả phụ thuộc vào cấu trúc PDF và phiên bản Acrobat. AcroXml không thực hiện OCR riêng. Tệp XML và ảnh có thể chứa dữ liệu nhạy cảm. Chỉ lưu kết quả ở nơi phù hợp với quyền truy cập của tài liệu.
