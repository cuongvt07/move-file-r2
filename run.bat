@echo off
title Script Dong Bo Anh Excel - R2

echo ===============================================
echo    SCRIPT DONG BO ANH EXCEL - CLOUDFLARE R2
echo ===============================================
echo.

echo Kiem tra cau hinh...
python check_setup.py
echo.

echo Nhan Enter de chay script chinh, hoac Ctrl+C de thoat...
pause >nul

echo.
echo Chay script chinh...
python main.py

echo.
echo Script da chay xong. Nhan phim bat ky de dong...
pause >nul
