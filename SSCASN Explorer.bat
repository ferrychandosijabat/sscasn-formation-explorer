@echo off
setlocal
cd /d "%~dp0"

if exist "%~dp0.venv\Scripts\pythonw.exe" (
    start "" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0launcher.pyw"
    exit /b 0
)

echo Menyiapkan lingkungan Python pertama kali (.venv)...
python -m venv .venv
call ".venv\Scripts\pip.exe" install -r requirements.txt
start "" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0launcher.pyw"
exit /b 0
