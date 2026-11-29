@echo off
setlocal
set FOUND=0
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":8501 " ^| findstr "LISTENING"') do (
    set FOUND=1
    taskkill /PID %%a /T /F >nul 2>&1
)
if "%FOUND%"=="0" (
    echo Tool is not currently running.
) else (
    echo Audit tool stopped.
)
pause
