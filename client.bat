@echo off
title Chay Script Tu Xa

echo ===============================================
echo     CHAY SCRIPT DONG BO ANH TU XA
echo ===============================================
echo.

if "%1"=="" (
    echo Su dung: client.bat [IP_CUA_MAY_CHU]
    echo.
    echo Vi du: client.bat 192.168.1.100
    echo.
    pause
    exit /b 1
)

set SERVER_IP=%1
set SERVER_PORT=5000

echo 🌐 Ket noi toi may chu: %SERVER_IP%:%SERVER_PORT%
echo.

echo Kiem tra ket noi...
ping -n 1 %SERVER_IP% >nul
if errorlevel 1 (
    echo ❌ Khong the ket noi toi %SERVER_IP%
    echo    Kiem tra lai IP hoac firewall
    pause
    exit /b 1
)
echo ✅ Ket noi OK

echo.
echo Gui lenh chay script...
curl -X POST http://%SERVER_IP%:%SERVER_PORT%/run
echo.

echo.
echo Kiem tra trang thai (mo web browser)...
start http://%SERVER_IP%:%SERVER_PORT%

echo.
echo Hoan thanh! Da gui lenh chay script toi may chu.
echo Mo trinh duyet de xem tien trinh.
echo.
pause
