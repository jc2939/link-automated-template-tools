@echo off
setlocal

rem ---- EDIT THIS before zipping: the web origin(s) your hosted add-in is served from. ----
rem Comma-separated, exactly as the browser reports it: https://host[:port], no trailing slash.
set "ORIGINS=https://localhost:3000"
rem -----------------------------------------------------------------------------------------

rem Developers: the folder containing the agent's .csproj. Default = the folder this script is in.
rem Only used when the exe has to be built. Testers never need this.
set "AGENT_DIR=%~dp0"

set "APP=ProjectLinks.Agent.exe"
set "SRC=%~dp0"
set "DEST=%LOCALAPPDATA%\ProjectLinks"

rem Build if the exe is missing, or when run as: install.bat /build  (forces a fresh build)
set "NEEDBUILD="
if /i "%~1"=="/build" set "NEEDBUILD=1"
if not exist "%SRC%%APP%" set "NEEDBUILD=1"
if defined NEEDBUILD (
  call :build
  if errorlevel 1 exit /b 1
)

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
exit /b 0

:build
rem Builds the self-contained windowless exe into bin\agent-publish and points SRC at it.
set "PROJECT="
for %%F in ("%AGENT_DIR%*.csproj") do set "PROJECT=%%~fF"
if not defined PROJECT (
  echo %APP% was not found, and there is no .csproj in %AGENT_DIR% to build it from.
  echo Put this script next to the agent's .csproj, or edit AGENT_DIR at the top.
  pause
  exit /b 1
)
where dotnet >nul 2>&1
if errorlevel 1 (
  echo %APP% was not found, and the .NET SDK is not installed so it cannot be built.
  echo Install the .NET 10 SDK, or use the tester package that already contains the exe.
  pause
  exit /b 1
)
echo Building %APP% (first time takes a minute and needs internet)...
dotnet publish "%PROJECT%" -c Release -p:AgentBackground=true -o "%AGENT_DIR%bin\agent-publish"
if errorlevel 1 (
  echo Build failed. See the messages above.
  pause
  exit /b 1
)
set "SRC=%AGENT_DIR%bin\agent-publish\"
exit /b 0