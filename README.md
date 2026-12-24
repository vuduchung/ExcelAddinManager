# Excel Add-in Manager

Ứng dụng Windows quản lý Excel Add-in định dạng `.xlam`.

## Chức năng bản đầu
- Chọn file .xlam và đặt tên hiển thị.
- Sao chép vào thư mục quản lý riêng.
- Đăng ký/kích hoạt thông qua Excel COM Automation.
- Bật/tắt và gỡ Add-in.
- Lưu danh sách Add-in theo tài khoản Windows.\n- Đóng gói file `.xlam` thành một EXE cài đặt độc lập; EXE tự giải nén Add-in vào `%APPDATA%\\Microsoft\\AddIns` và đăng ký/kích hoạt trong Excel.

## Phạm vi cài đặt
- Tài khoản hiện tại: lưu trong `%LOCALAPPDATA%\ExcelAddinManager\Addins`.
- Tất cả người dùng: lưu file dùng chung trong `%PROGRAMDATA%\ExcelAddinManager\Addins`. Cần quyền quản trị để ghi vào thư mục này. Mỗi tài khoản Windows vẫn phải có trạng thái đăng ký Excel riêng.

## Tạo EXE cài đặt độc lập\n1. Mở Excel Add-in Manager trên máy tạo bộ cài.\n2. Chọn file `.xlam`.\n3. Nhấn **Tạo EXE cài đặt độc lập (kèm file .xlam)** và chọn nơi lưu.\n4. Chép duy nhất file `*-Setup.exe` sang máy Windows đích và chạy.\n5. Bộ cài chép Add-in vào `%APPDATA%\\Microsoft\\AddIns`, sau đó dùng Excel COM để đăng ký và kích hoạt.\n\nBộ cài không cần .NET trên máy đích vì EXE nền được publish self-contained. Máy đích vẫn cần Microsoft Excel desktop. Macro có thể cần được cho phép theo chính sách Trust Center của Excel.\n\n## Yêu cầu
- Windows 10/11.
- Microsoft Excel desktop đã cài đặt.
- Excel hỗ trợ COM Automation.

## Build thủ công
Cài .NET 8 SDK, sau đó chạy:
```powershell
dotnet publish .\ExcelAddinManager\ExcelAddinManager.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true
```
File EXE nằm trong `ExcelAddinManager\bin\Release\net8.0-windows\win-x64\publish\ExcelAddinManager.exe`.

## Lưu ý
Đây là bản MVP ban đầu. Excel COM Automation yêu cầu Excel desktop được cài trên máy. Add-in cần được tin cậy trong Trust Center nếu Excel chặn macro.


## Build trực tiếp trên Windows (không dùng GitHub Actions)

1. Cài **.NET 8 SDK** (không chỉ .NET Runtime): https://dotnet.microsoft.com/download/dotnet/8.0
2. Tải mã nguồn từ nút **Code → Download ZIP** hoặc clone repository.
3. Giải nén toàn bộ thư mục.
4. Nhấp đúp `build-local.bat`.
5. Khi hoàn tất, EXE nằm tại `ExcelAddinManager\bin\Release\net8.0-windows\win-x64\publish\ExcelAddinManager.exe`.

Script sẽ tự restore và publish bản Windows x64 self-contained. Máy build cần kết nối Internet lần đầu để tải các gói NuGet. Nếu lỗi, giữ cửa sổ lại và gửi ảnh thông báo lỗi để xử lý.


## Chọn icon cho EXE khi build
Khi chạy `build-local.bat`, hộp thoại chọn file `.ico` sẽ xuất hiện. Chọn ảnh PNG để gắn vào EXE; ảnh được thu phóng vừa khung vuông 256×256, giữ nền trong suốt và tự chuyển thành ICO. Bấm Cancel để dùng icon mặc định.


## Dùng PNG làm icon EXE
Khi chạy `build-local.bat`, chọn ảnh `.png`. Script sẽ tự chuyển ảnh thành file `.ico` 256×256 có nền trong suốt để nhúng vào EXE. Ảnh vuông, độ phân giải từ 256×256 trở lên được khuyến nghị. Bấm Cancel để dùng icon mặc định.


## Icon riêng cho bộ cài EXE của Add-in
Khi nhấn **Tạo EXE cài đặt độc lập (kèm file .xlam)**, sau khi chọn nơi lưu bộ cài, ứng dụng sẽ hỏi ảnh PNG dùng làm biểu tượng của chính file Setup.exe. Chọn PNG hoặc bấm Cancel để dùng icon mặc định. Ảnh được căn giữa trên nền trong suốt và chuyển thành icon 256×256 trước khi nhúng vào EXE.
