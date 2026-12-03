@echo off
REM Plant de agent maandelijks in: op dag 1, 2, 3, 5 en 10 van elke maand om 10:00
REM (de waarden komen begin van de maand vrij; latere runs vangen vertragingen en herzieningen op)
cd /d "%~dp0"
schtasks /Create /F /TN "Indices agent" /SC MONTHLY /D 1,2,3,5,10 /ST 10:00 /TR "\"%~dp0run_agent_stil.bat\""
echo.
echo Taak "Indices agent" aangemaakt. Controleer in Taakplanner (Task Scheduler).
pause
