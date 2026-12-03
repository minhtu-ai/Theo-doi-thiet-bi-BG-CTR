@echo off
title Theo Doi Thiet Bi BG - Launcher
cd /d "E:\Theo dõi thiết bị BG"

:: Kiểm tra xem port 3000 đã có tiến trình nào lắng nghe chưa
netstat -ano | findstr :3000 | findstr LISTENING >nul
if errorlevel 1 (
    echo Dang khoi dong may chu backend...
    start /min "" cmd /c "node server.js"
    timeout /t 2 /nobreak >nul
)

:: Mở thẳng ứng dụng trên trình duyệt mặc định
echo Dang mo ung dung tren trinh duyet...
start http://localhost:3000
