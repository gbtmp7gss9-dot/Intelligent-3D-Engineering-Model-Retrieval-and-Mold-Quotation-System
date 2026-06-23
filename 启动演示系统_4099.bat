@echo off
chcp 65001 >nul
cd /d %~dp0
if not exist .venv\Scripts\python.exe (
  echo [1/2] Creating virtual environment...
  py -3 -m venv .venv
  if errorlevel 1 python -m venv .venv
)
echo [2/2] Installing dependencies...
call .venv\Scripts\activate.bat
python -m pip install -r requirements.txt
python quotation_app.py
pause
