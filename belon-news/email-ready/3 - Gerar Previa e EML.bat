@echo off
chcp 65001 >nul
title Belon News
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Gerar-EML.ps1" %*
echo.
pause
