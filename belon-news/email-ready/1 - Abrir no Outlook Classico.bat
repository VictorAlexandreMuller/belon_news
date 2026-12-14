@echo off
chcp 65001 >nul
title Belon News
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Abrir-no-Outlook-Classico.ps1" %*
echo.
pause
