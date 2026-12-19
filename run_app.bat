@echo off
cd /d "%~dp0"
echo Starting Smart School Directory at http://localhost:5000 ...
echo Press Ctrl+C in this window to stop the server.
echo.
"%~dp0.venv\Scripts\python.exe" "%~dp0app.py"
pause
