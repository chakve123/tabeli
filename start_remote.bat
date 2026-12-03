@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
title ტაბელის ატვირთვა (დისტანციური წვდომით)
python app.py --remote
pause
