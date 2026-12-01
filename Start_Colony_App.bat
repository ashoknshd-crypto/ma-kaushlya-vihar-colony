@echo off
cd /d "%~dp0"
echo Starting ColonySheet Server...
start "" http://localhost:8080
python run.py
pause
