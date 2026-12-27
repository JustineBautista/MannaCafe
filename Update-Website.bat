@echo off
title Manna Cafe - Website Updater
cd /d "%~dp0"
python update_website.py
echo.
pause
