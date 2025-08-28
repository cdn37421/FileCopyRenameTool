@echo off
chcp 65001 > nul
title Batch File Processor Tool
cls
echo.
echo ==========================================
echo     Batch File Processor Tool v2.0
echo ==========================================
echo.
echo This tool helps you:
echo - Copy a source file multiple times
echo - Rename copies based on a parts list  
echo - Compress all files into 7z/zip archive
echo.
echo Starting application...
echo.

cd /d "%~dp0"

powershell.exe -ExecutionPolicy Bypass -File "%~dp0BatchProcessor.ps1"

echo.
echo Tool has been closed.
echo Thank you for using Batch File Processor!
echo.
pause
