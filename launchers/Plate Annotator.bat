@echo off
rem Plate Annotator launcher for Windows.
rem Double-click to start. Keep this window open while you use the app; closing it stops the app.
title Plate Annotator - keep this window open while you use the app

set "APP_URL=https://github.com/davwul/plate-annotator/archive/refs/heads/main.zip"
set "PATH=%USERPROFILE%\.local\bin;%PATH%"

where uv >nul 2>nul
if %errorlevel%==0 goto start

echo Setting up Plate Annotator (one time only, takes about a minute)...
powershell -NoProfile -ExecutionPolicy ByPass -Command "irm https://astral.sh/uv/install.ps1 | iex"
where uv >nul 2>nul
if %errorlevel%==0 goto start
echo.
echo Could not install uv. Please check your internet connection, or ask IT whether
echo installing https://astral.sh/uv is allowed on this computer.
pause
exit /b 1

:start
rem Install or update to the latest version on GitHub. If that fails (e.g. offline),
rem keep using the version that is already installed.
echo Checking for updates...
uv tool install --quiet --reinstall-package plate-annotator --refresh-package plate-annotator "plate-annotator @ %APP_URL%" 2>nul
if %errorlevel%==0 goto run
where plate-annotator >nul 2>nul
if %errorlevel%==0 goto offline
echo.
echo Could not download Plate Annotator. Please check your internet connection.
pause
exit /b 1

:offline
echo Could not check for updates (offline?). Starting the version you already have.

:run
echo.
echo Starting Plate Annotator... your browser will open in a moment.
echo Keep this window open while you use the app.
plate-annotator
pause
