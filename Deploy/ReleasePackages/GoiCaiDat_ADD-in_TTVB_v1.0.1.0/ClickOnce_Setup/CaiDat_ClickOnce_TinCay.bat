@echo off
title Cai dat ADD-in TTVB (ClickOnce Tin cay)
chcp 65001 >nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\Install-Addin.ps1" -UseClickOnce
pause