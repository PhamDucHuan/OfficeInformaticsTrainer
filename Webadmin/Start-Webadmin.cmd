@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
set "MOS_PHP=php.exe"
where php.exe >nul 2>&1
if errorlevel 1 (
    if exist "D:\xampp\php\php.exe" set "MOS_PHP=D:\xampp\php\php.exe"
    if exist "C:\xampp\php\php.exe" set "MOS_PHP=C:\xampp\php\php.exe"
)
"%MOS_PHP%" -r "exit(extension_loaded('pdo_sqlite') && extension_loaded('mbstring') ? 0 : 1);"
if errorlevel 1 (
    echo Cần PHP với pdo_sqlite và mbstring. Xem README.md.
    pause
    exit /b 1
)
"%MOS_PHP%" setup.php
echo Webadmin: http://127.0.0.1:8765/
echo Giữ cửa sổ này mở khi sử dụng MOS Trainer. Nhấn Ctrl+C để dừng.
"%MOS_PHP%" -S 127.0.0.1:8765 -t public
pause
