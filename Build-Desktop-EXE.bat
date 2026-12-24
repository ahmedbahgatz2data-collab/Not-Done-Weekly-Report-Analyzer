@echo off
setlocal
title Build Windows EXE Installer (Electron)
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
  echo Installing Electron and electron-builder...
  call npm.cmd install --no-save --legacy-peer-deps electron electron-builder
  if errorlevel 1 goto :fail
) else if not exist "node_modules\electron-builder" (
  echo Installing electron-builder...
  call npm.cmd install --no-save --legacy-peer-deps electron-builder
  if errorlevel 1 goto :fail
)

if "%PREBUILT%"=="0" (
  echo Building frontend and standalone server...
  call npm.cmd run build
  if errorlevel 1 goto :fail
  call node scripts\build-desktop.mjs
  if errorlevel 1 goto :fail
) else (
  echo Using prebuilt UI and server bundle.
)

echo Packaging Windows NSIS Installer and Fast ZIP in release\ ...
call npx.cmd electron-builder --win nsis zip --config.directories.output=release --config.win.signAndEditExecutable=false
if errorlevel 1 goto :fail

echo.
echo Done! Check the "release" folder for the Installer (.exe) and Fast ZIP (.zip).
pause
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
echo Build failed. Check the error message above.
pause
exit /b 1
