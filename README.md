# Excel Add-in Manager

Ứng dụng Windows quản lý Excel Add-in định dạng `.xlam`.

## Chức năng bản đầu
- Chọn file .xlam và đặt tên hiển thị.
- Sao chép vào thư mục quản lý riêng.
- Đăng ký/kích hoạt thông qua Excel COM Automation.
- Bật/tắt và gỡ Add-in.
- Lưu danh sách Add-in theo tài khoản Windows.

## Phạm vi cài đặt
- Tài khoản hiện tại: lưu trong `%LOCALAPPDATA%\ExcelAddinManager\Addins`.
- Tất cả người dùng: lưu file dùng chung trong `%PROGRAMDATA%\ExcelAddinManager\Addins`. Cần quyền quản trị để ghi vào thư mục này. Mỗi tài khoản Windows vẫn phải có trạng thái đăng ký Excel riêng.

## Yêu cầu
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
