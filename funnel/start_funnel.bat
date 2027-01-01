@echo off
cd /d "%~dp0.."
echo Starting weDance Funnel at http://127.0.0.1:8088 ...
start "" "http://127.0.0.1:8088"
python funnel\funnel_app.py 8088
pause
