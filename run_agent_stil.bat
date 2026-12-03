@echo off
cd /d "%~dp0"
if not exist data mkdir data
python indices_agent.py >> data\laatste_run.txt 2>&1
