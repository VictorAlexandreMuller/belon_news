@echo off
chcp 65001 >nul
title Belon News
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Criar-Rascunho-Graph.ps1" %*
echo.
pause
