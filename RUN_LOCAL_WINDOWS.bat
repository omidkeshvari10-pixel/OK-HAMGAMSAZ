@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -3 -m venv .venv
call .venv\Scripts\activate
python -m pip install -r requirements.txt
python app.py
pause
