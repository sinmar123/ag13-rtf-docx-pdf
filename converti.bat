@echo off
chcp 65001 >nul
cd /d "%~dp0"
python3 converti_relazione.py config.json
pause
