@echo off
setlocal

rem ---- EDIT THIS before zipping: the web origin(s) your hosted add-in is served from. ----
rem Comma-separated, exactly as the browser reports it: https://host[:port], no trailing slash.
set "ORIGINS=https://localhost:3000"
rem -----------------------------------------------------------------------------------------

set "APP=ProjectLinks.Agent.exe"
set "SRC=%~dp0"
set "DEST=%LOCALAPPDATA%\ProjectLinks"

if not exist "%SRC%%APP%" (
  echo Could not find %APP% next to this script.
  pause
  exit /b 1
)

echo Stopping any running copy...
taskkill /f /im %APP% >nul 2>&1

echo Installing to %DEST% ...
xcopy "%SRC%*" "%DEST%\" /y /e /i >nul
if errorlevel 1 (
  echo Copy failed. Close the agent and try again.
  pause
  exit /b 1
)

echo Saving settings...
rem setx makes it permanent for future logins; set makes it apply to the copy started below.
setx OFFICE_LINKS_ORIGINS "%ORIGINS%" >nul
set "OFFICE_LINKS_ORIGINS=%ORIGINS%"

echo Registering start at login...
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Run" /v ProjectLinksAgent /t REG_SZ /d "\"%DEST%\%APP%\"" /f >nul

echo Starting the agent...
start "" "%DEST%\%APP%"

echo.
echo Done. The Project Links agent is running and will start automatically when you sign in.
echo If something goes wrong, send the log: %DEST%\agent.log
pause
