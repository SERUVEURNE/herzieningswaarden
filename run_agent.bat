@echo off
cd /d "%~dp0"
python indices_agent.py %*
if "%1"=="" start "" "%~dp0dashboard.html"
