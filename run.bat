@echo off
chcp 65001 >nul
cd /d "%~dp0app"
echo ================================================
echo   سيستم حسابدارى بارچالانى
echo   آدرس: http://localhost:8000
echo   براى توقف: Ctrl+C
echo ================================================
python server.py
pause
