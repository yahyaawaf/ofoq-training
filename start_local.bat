@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe python -m venv .venv
if errorlevel 1 goto error
call .venv\Scripts\activate.bat
python -m pip install -r requirements.txt
if errorlevel 1 goto error
set DEMO_MODE=1
set APP_ENV=development
python -m flask --app app init-db
if errorlevel 1 goto error
start "" http://127.0.0.1:5000
python app.py
goto end
:error
echo Installation failed. Please verify Python 3.11 or newer and an internet connection.
pause
:end
