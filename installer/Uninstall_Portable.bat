@echo off
setlocal
title Go cai dat Portable - PPT Motion Bank

set "ADDINS_DIR=%APPDATA%\Microsoft\AddIns"
set "PPAM_DST=%ADDINS_DIR%\MotionBank.ppam"
set "PORTABLE_APP_DST=%ADDINS_DIR%\PPTMotionBank"

echo ==================================================
echo   PPT Motion Bank - Go cai dat che do Portable
echo ==================================================

echo [1/3] Go khoa Registry Add-in PowerPoint...
reg delete "HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\MotionBank" /f >nul 2>&1

echo [2/3] Xoa tep MotionBank.ppam...
if exist "%PPAM_DST%" del /F /Q "%PPAM_DST%"

echo [3/3] Xoa thu muc ung dung Portable...
if exist "%PORTABLE_APP_DST%" rmdir /S /Q "%PORTABLE_APP_DST%"

echo Da go cai dat thanh cong PPT Motion Bank Portable!
pause
endlocal
