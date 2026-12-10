@echo off
title Cai dat ADD-in TTVB - Duoc Pham (IT Engineer)
chcp 65001 >nul
echo ==================================================================
echo   CAI DAT ADD-IN CHUAN HOA THE THUC VAN BAN (ND 30 ^& DANG 36-HD)
echo   Tac gia: Duoc Pham - IT Engineer
echo ==================================================================
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Addin.ps1"
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [LOI] Cai dat chua thanh cong. Neu ban thay thong bao hoi quyen hoac chung chi,
    echo hay thu nhap chuot phai vao CaiDat_AddIn.bat va chon "Run as administrator".
    pause
) else (
    echo.
    pause
)
