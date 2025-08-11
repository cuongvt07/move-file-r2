@echo off
title Server Script Dong Bo Anh - R2

echo ===============================================
echo    KHOI DONG SERVER SCRIPT DONG BO ANH
echo ===============================================
echo.

echo Lay IP cua may...
for /f "tokens=2 delims=:" %%a in ('ipconfig ^| findstr /i "IPv4"') do (
    for /f "tokens=1" %%b in ("%%a") do (
        set LOCAL_IP=%%b
        goto :found
    )
)
:found

echo 📡 IP cua may: %LOCAL_IP%
echo 🌐 Cac may khac co the truy cap: http://%LOCAL_IP%:5000
echo.

echo Khoi dong server...
python server.py

echo.
echo Server da dung. Nhan phim bat ky de dong...
pause >nul
