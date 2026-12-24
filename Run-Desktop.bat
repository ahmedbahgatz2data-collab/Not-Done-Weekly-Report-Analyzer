@echo off
setlocal
title Not Done Weekly Report Analyzer - Desktop Setup & Launch
cd /d "%~dp0"

call :ensure_node
if errorlevel 1 goto :fail

set "PREBUILT=0"
if exist "dist\index.html" if exist "dist-server\server.mjs" set "PREBUILT=1"

if not exist "node_modules\express" (
  if "%PREBUILT%"=="1" (
    echo Installing lightweight runtime packages...
    call npm.cmd install --omit=dev --legacy-peer-deps
  ) else (
    echo Installing project dependencies...
    call npm.cmd install --legacy-peer-deps
  )
  if errorlevel 1 goto :fail
)

if not exist "node_modules\electron" (
  echo Installing Electron runtime for Desktop...
  call npm.cmd install --no-save --legacy-peer-deps electron
  if errorlevel 1 goto :fail
)

if "%PREBUILT%"=="0" (
  echo Building UI & local server bundle...
  call npm.cmd run build
  if errorlevel 1 goto :fail
  call node scripts\build-desktop.mjs
  if errorlevel 1 goto :fail
) else (
  echo Using prebuilt UI & server bundle (fast launch).
)

echo Launching Electron Desktop App...
call npx.cmd electron .
if errorlevel 1 goto :fail
goto :eof

:ensure_node
where node >nul 2>nul
if %ERRORLEVEL% EQU 0 exit /b 0

if exist "%ProgramFiles%\nodejs\node.exe" (
  set "PATH=%ProgramFiles%\nodejs;%PATH%"
  exit /b 0
)
if exist "%ProgramFiles(x86)%\nodejs\node.exe" (
  set "PATH=%ProgramFiles(x86)%\nodejs;%PATH%"
  exit /b 0
)
if exist "%LOCALAPPDATA%\Programs\nodejs\node.exe" (
  set "PATH=%LOCALAPPDATA%\Programs\nodejs;%PATH%"
  exit /b 0
)
if exist "%~dp0.node\node.exe" (
  set "PATH=%~dp0.node;%PATH%"
  exit /b 0
)

echo Node.js was not found on this PC.
echo Downloading portable Node.js 22 LTS locally (no admin rights required)...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\setup-node.ps1"
if errorlevel 1 (
  echo Could not download Node.js automatically. Please install Node.js LTS from https://nodejs.org/
  exit /b 1
)
set "PATH=%~dp0.node;%PATH%"
node -v
exit /b %ERRORLEVEL%

:fail
echo.
echo Setup failed. Check the error message above.
pause
exit /b 1
