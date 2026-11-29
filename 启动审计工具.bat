@echo off
setlocal
cd /d "%~dp0"

rem Check whether port 8501 is already in use (tool already running)
netstat -ano | findstr ":8501 " | findstr "LISTENING" >nul 2>&1
if not errorlevel 1 (
    echo Tool is already running on port 8501. Please stop it first,
    echo using the sidebar close button or the close script.
    pause
    exit /b 1
)

echo Starting audit tool... The browser will open automatically when ready.
".venv\Scripts\streamlit.exe" run app.py --server.port 8501 --server.headless false
pause
