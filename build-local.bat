@echo off
setlocal
title Excel Add-in Manager - Local Build

cd /d "%~dp0"
set "PROJECT=ExcelAddinManager\ExcelAddinManager.csproj"
set "OUT=ExcelAddinManager\bin\Release\net8.0-windows\win-x64\publish"
set "ICON="

echo ==========================================
echo   Excel Add-in Manager - Build Windows EXE
echo ==========================================
echo.

if not exist "%PROJECT%" (
  echo [ERROR] Khong tim thay project:
  echo %PROJECT%
  goto :failed
)

where dotnet >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Chua cai .NET 8 SDK hoac dotnet chua co trong PATH.
  echo Hay cai .NET 8 SDK tu:
  echo https://dotnet.microsoft.com/download/dotnet/8.0
  goto :failed
)

echo [1/4] Kiem tra .NET SDK...
dotnet --list-sdks
echo.

echo [2/4] Chon anh PNG cho file EXE...
echo Hop thoai se cho phep chon file .png; WIC se tu dong chuyen sang .ico.
echo Neu bam Cancel, EXE se dung icon mac dinh.
if exist "%~dp0select-icon.ps1" (
  for /f "usebackq delims=" %%I in (`powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0select-icon.ps1"`) do set "ICON=%%I"
) else (
  echo [INFO] Khong co bo chon PNG, se dung icon mac dinh.
)
if defined ICON (
  if exist "%ICON%" (
    echo [INFO] PNG da chuyen thanh icon: %ICON%
  ) else (
    echo [WARNING] Khong tim thay file icon, se dung icon mac dinh.
    set "ICON="
  )
) else (
  echo [INFO] Khong chon PNG rieng.
)
echo.

echo [3/4] Restore packages...
dotnet restore "%PROJECT%"
if errorlevel 1 goto :failed

echo.
echo [4/4] Publish self-contained Windows x64 EXE...
if defined ICON (
  dotnet publish "%PROJECT%" -c Release -r win-x64 --self-contained true ^
    -p:PublishSingleFile=true ^
    -p:IncludeNativeLibrariesForSelfExtract=true ^
    -p:EnableCompressionInSingleFile=true ^
    -p:ApplicationIcon="%ICON%"
) else (
  dotnet publish "%PROJECT%" -c Release -r win-x64 --self-contained true ^
    -p:PublishSingleFile=true ^
    -p:IncludeNativeLibrariesForSelfExtract=true ^
    -p:EnableCompressionInSingleFile=true
)
if errorlevel 1 goto :failed

echo.
if not exist "%OUT%\ExcelAddinManager.exe" (
  echo [ERROR] Publish ket thuc nhung khong tim thay EXE.
  goto :failed
)

echo [SUCCESS] Build hoan tat!
echo File EXE:
echo %CD%\%OUT%\ExcelAddinManager.exe
echo.
explorer "%CD%\%OUT%"
pause
exit /b 0

:failed
echo.
echo [FAILED] Build khong thanh cong. Hay chup man hinh loi va gui lai.
pause
exit /b 1
