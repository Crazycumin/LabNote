@echo off
chcp 65001 >nul
cd /d "%~dp0"

if exist ".run\preview.db" set "LABNOTE_DB=.run\preview.db"
if not exist "data" mkdir "data"

echo.
echo   LabNote
echo   ------------------------------------
echo   DB  : %LABNOTE_DB%
echo   Log : data\server.log
echo   Phone: http://PC-IP:8765  (same WiFi)
echo   Ctrl+C to stop; crashes restart automatically
echo.

:loop
python app.py %* >> "data\server.log" 2>&1
echo [%date% %time%] server exited, restarting in 3s...
timeout /t 3 >nul
goto loop
