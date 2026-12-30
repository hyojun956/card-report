@echo off
chcp 65001 >nul
python -X utf8 "%~dp0card.py" %*
pause
