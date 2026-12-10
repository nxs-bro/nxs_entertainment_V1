@echo off
title NXS site (keep this window open)
cd /d "%~dp0"
start "" http://localhost:8080
python run-site.py
pause
