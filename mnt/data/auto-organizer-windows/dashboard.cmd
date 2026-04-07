@echo off
echo.
echo  ============================================================
echo   AUTO ORGANIZER  --  Dashboard BI
echo  ============================================================
echo.
echo  Iniciando... aguarde.
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0dashboard.ps1"
if %ERRORLEVEL% neq 0 (
    echo.
    echo  [ERRO] dashboard.ps1 falhou com codigo %ERRORLEVEL%
    echo.
    pause
)