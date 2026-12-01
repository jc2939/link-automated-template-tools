@echo off
setlocal
set "APP=ProjectLinks.Agent.exe"
set "DEST=%LOCALAPPDATA%\ProjectLinks"

taskkill /f /im %APP% >nul 2>&1
reg delete "HKCU\Software\Microsoft\Windows\CurrentVersion\Run" /v ProjectLinksAgent /f >nul 2>&1
reg delete "HKCU\Environment" /v OFFICE_LINKS_ORIGINS /f >nul 2>&1
rem Leave the install folder first: Windows cannot delete a folder this script is running from.
cd /d "%TEMP%"
rmdir /s /q "%DEST%" >nul 2>&1

echo Project Links agent removed.
pause