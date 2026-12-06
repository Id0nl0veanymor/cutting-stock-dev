@echo off
setlocal
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" %*
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" (
    echo [FAILED] Installation did not complete. See messages above.
) else (
    echo [OK] Done. See messages above.
)
echo.
pause
exit /b %RC%
