@echo off
setlocal
title Cai dat Portable - PPT Motion Bank

set "SCRIPT_DIR=%~dp0"
set "ADDINS_DIR=%APPDATA%\Microsoft\AddIns"
set "PPAM_SRC=%SCRIPT_DIR%ppt_ribbon\MotionBank.ppam"
set "PORTABLE_APP_SRC=%SCRIPT_DIR%..\release\MotionBank"
set "PORTABLE_APP_DST=%ADDINS_DIR%\PPTMotionBank"

echo ==================================================
echo   PPT Motion Bank - Cai dat che do Portable
echo ==================================================

if not exist "%ADDINS_DIR%" mkdir "%ADDINS_DIR%"

if exist "%PORTABLE_APP_SRC%\MotionBank.exe" (
    echo [1/3] Sao chep ung dung MotionBank sang %PORTABLE_APP_DST%...
    xcopy "%PORTABLE_APP_SRC%" "%PORTABLE_APP_DST%\" /E /I /Y /Q >nul
) else (
    echo [CANH BAO] Khong tim thay %PORTABLE_APP_SRC%\MotionBank.exe. Hay chay build_release.ps1 truoc.
)

if exist "%PPAM_SRC%" (
    echo [2/3] Sao chep MotionBank.ppam vao %ADDINS_DIR%...
    copy /Y "%PPAM_SRC%" "%ADDINS_DIR%\MotionBank.ppam" >nul

    echo [3/3] Kich hoat Add-in PowerPoint trong Registry HKCU...
    reg add "HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\MotionBank" /v "Path" /t REG_SZ /d "%ADDINS_DIR%\MotionBank.ppam" /f >nul
    reg add "HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\MotionBank" /v "AutoLoad" /t REG_DWORD /d 1 /f >nul
    echo Hoan tat! Hay khoi dong lai PowerPoint de thay nut Motion Bank tren tab Home / Animations.
) else (
    echo [CANH BAO] Chua co tep %PPAM_SRC%.
    echo Vui long xem installer\ppt_ribbon\BUILD_PPAM_GUIDE.md de tao MotionBank.ppam truoc khi tich hop Ribbon.
)

pause
endlocal
