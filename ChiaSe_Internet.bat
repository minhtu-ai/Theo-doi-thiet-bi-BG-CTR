@echo off
chcp 65001 >nul
title CHIA SE WEB APP INTERNET - THEO DOI THIET BI BG
cd /d "E:\Theo dõi thiết bị BG"

:: Khởi động server port 3000 nếu chưa chạy
netstat -ano | findstr :3000 | findstr LISTENING >nul
if errorlevel 1 (
    echo Dang khoi dong may chu Web App...
    start /min "" cmd /c "node server.js"
    timeout /t 2 /nobreak >nul
)

echo ====================================================================
echo   WEB APP THEO DOI THIET BI SAN XUAT - XUONG BOT GIAT
echo ====================================================================
echo   1. Link trong mang WiFi / LAN cong ty:
echo      http://192.168.1.242:3000
echo.
echo   2. Dang tao Link Internet (4G / Ngoai cong ty)...
echo ====================================================================
node -e "const lt=require('localtunnel');(async()=>{const t=await lt({port:3000});console.log('\n  >>> LINK CHIA SE INTERNET (Copy gui Zalo/Email): ' + t.url + '\n');})();"
pause
