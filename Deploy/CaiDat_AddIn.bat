@echo off
chcp 65001 >nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Addin.ps1"
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Cai dat gap loi. Vui long kiem tra lai thong bao o tren.
    pause
) else (
    echo.
    pause
)

