@echo off
setlocal
rem Installs, updates or removes the reference panel in Word, for this user only. No administrator rights needed.
title Reference panel for Word
set "ID=b6ac47f5-2375-4e67-abeb-ac15fa52a08e"
set "URL=https://m-nightlight.github.io/word-reference-panel/manifest.xml"
set "DIR=%LOCALAPPDATA%\ReferencePanel"
set "FILE=%DIR%\manifest.xml"
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"

echo.
echo   Reference panel for Word
echo.
reg query "%KEY%" /v "%ID%" >nul 2>&1
if errorlevel 1 goto install
echo   It is already installed.
set "ANS="
set /p "ANS=  Press Enter to update it, or type R and Enter to remove it: "
if /i "%ANS:~0,1%"=="R" goto remove

:install
if not exist "%DIR%" mkdir "%DIR%"
curl.exe -fsSL -o "%FILE%.new" "%URL%" 2>nul
if errorlevel 1 powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol='Tls12'; Invoke-WebRequest -UseBasicParsing $env:URL -OutFile ($env:FILE+'.new')" >nul 2>&1
findstr /c:"%ID%" "%FILE%.new" >nul 2>&1
if errorlevel 1 goto nodownload
move /y "%FILE%.new" "%FILE%" >nul
if errorlevel 1 goto failed
reg add "%KEY%" /v "%ID%" /t REG_SZ /d "%FILE%" /f >nul
if errorlevel 1 goto failed
echo   Done. Close all Word windows and open Word again.
echo   The button "Reference panel" is then on the Home tab.
goto end

:remove
reg delete "%KEY%" /v "%ID%" /f >nul
if errorlevel 1 goto failed
del /q "%FILE%" >nul 2>&1
rmdir "%DIR%" >nul 2>&1
echo   Removed. Close all Word windows and open Word again.
goto end

:nodownload
del /q "%FILE%.new" >nul 2>&1
echo   Could not download the panel. Check the internet connection and try again.
echo   Nothing was changed.
goto end

:failed
echo   Windows did not allow the change. On a work computer the IT department may have to install it.

:end
echo.
pause
