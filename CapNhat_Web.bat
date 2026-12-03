@echo off
chcp 65001 >nul
title CAP NHAT WEB APP TU DONG (GITHUB -> VERCEL)
cd /d "E:\Theo dõi thiết bị BG"

echo ====================================================================
echo   1. KIEM TRA VA DONG GOI CODE (BUILD TEST)...
echo ====================================================================
call npm run build
if errorlevel 1 (
    echo.
    echo [LOI] Code bi loi cu phap! Huy qua trinh cap nhat.
    pause
    exit /b 1
)

echo.
echo ====================================================================
echo   2. KIEM TRA THAY DOI TREN GIT...
echo ====================================================================
git status -s
echo.
set /p MSG="Nhap ghi chu cap nhat (hoac nhan Enter de dung ngay gio): "
if "%MSG%"=="" set MSG=Cap nhat Web App %date% %time%

git add -A
git commit -m "%MSG%"
echo.
echo ====================================================================
echo   3. DAY CODE LEN GITHUB (VERCEL SE TU DONG CAP NHAT SAU ~30 GIAY)...
echo ====================================================================
git push -u origin main
if errorlevel 1 (
    echo.
    echo [CHU Y] Chua ket noi link GitHub hoac can dang nhap GitHub.
    echo Hay xem Buoc 1 trong file HUONG_DAN_DEPLOY_WEB.md
    pause
    exit /b 1
)

echo.
echo ====================================================================
echo   THANH CONG! Web App se tu dong cap nhat ban moi sau khoang 30 giay.
echo   Moi nguoi chi can tai lai trang (F5) la co ban moi nhat!
echo ====================================================================
pause
