@echo off
cd /d "%~dp0"
netstat -ano | findstr ":8765 " | findstr "LISTENING" >nul
if %errorlevel%==0 (
    echo Vendor Reconciliation Studio is already running on http://127.0.0.1:8765
    start "" http://127.0.0.1:8765
    exit /b 0
)
echo Starting Vendor Reconciliation Studio on http://127.0.0.1:8765 ...
start "" cmd /c "timeout /t 2 /nobreak >nul && start http://127.0.0.1:8765"
python -m uvicorn backend.app:app --host 127.0.0.1 --port 8765
pause
