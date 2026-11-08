@echo off
rem ===========================================================================
rem  Estimate Builder - setup for Windows
rem
rem  Double-click this once. It gets everything the app needs, puts a shortcut
rem  on your Desktop, and starts it. You need a web browser; nothing else.
rem
rem  Administrator rights are NOT required. Node.js, if it isn't already on this
rem  PC, is placed in a "runtime" folder beside the app rather than installed
rem  into Windows - nothing on the machine is changed, and removing the app is
rem  just deleting its folder.
rem ===========================================================================

setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

rem This script lives in "windows"; the app folder sits one level up.
for %%I in ("%~dp0..") do set "ROOT=%%~fI"
set "APPDIR=%ROOT%\app"
set "RUNTIME=%ROOT%\runtime\node"
set "DATADIR=%LOCALAPPDATA%\Estimate Builder"

echo.
echo   =================================================
echo    Estimate Builder  --  setup
echo   =================================================
echo.

if not exist "%APPDIR%\server.js" (
  echo   Could not find the application files.
  echo.
  echo   Expected to find:  %APPDIR%\server.js
  echo.
  echo   This script must stay inside the "windows" folder of the
  echo   Estimate Builder folder. If it was copied out on its own,
  echo   put it back and run it from there.
  echo.
  pause
  exit /b 1
)

where powershell.exe >nul 2>nul
if errorlevel 1 (
  echo   Windows PowerShell was not found, so this script cannot continue.
  echo   Install Node.js by hand from https://nodejs.org/ and then start the
  echo   app with "Estimate Builder.bat" in the folder above.
  echo.
  pause
  exit /b 1
)

rem --- 1. Node.js -----------------------------------------------------------
echo   [1/4] Looking for Node.js...
set "NODEEXE="
for /f "usebackq delims=" %%L in (`powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0_get-node.ps1" -Target "%RUNTIME%" 2^>^&1`) do (
  set "LINE=%%L"
  set "PREFIX=!LINE:~0,9!"
  if "!PREFIX!"=="NODEPATH=" (set "NODEEXE=!LINE:~9!") else (echo !LINE!)
)

if not defined NODEEXE (
  echo.
  echo   Setup cannot continue without Node.js.
  echo.
  pause
  exit /b 1
)
for %%I in ("!NODEEXE!") do set "NODEEXE=%%~fI"
echo         using !NODEEXE!

rem --- 2. does the app load? ------------------------------------------------
echo.
echo   [2/4] Checking the application...
pushd "%APPDIR%"
"!NODEEXE!" -e "require('./lib/docx');require('./lib/calc');require('./lib/qr');require('./lib/zip');console.log('        all parts loaded.')"
set "LOADOK=!errorlevel!"
popd
if not "!LOADOK!"=="0" (
  echo         The application files did not load correctly.
  echo         The copy may be incomplete - try unzipping it again.
  echo.
  pause
  exit /b 1
)

rem --- 3. data folder -------------------------------------------------------
echo.
echo   [3/4] Preparing your data folder...
if not exist "%DATADIR%" mkdir "%DATADIR%"
echo         %DATADIR%

rem --- 4. Desktop shortcut --------------------------------------------------
echo.
echo   [4/4] Adding a Desktop shortcut...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$w=New-Object -ComObject WScript.Shell; $s=$w.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) 'Estimate Builder.lnk')); $s.TargetPath='%ROOT%\Estimate Builder.bat'; $s.WorkingDirectory='%ROOT%'; $s.Description='Creative Event Organizers - estimates and invoices'; $s.Save()" >nul 2>nul
if errorlevel 1 (
  echo         Could not create the shortcut. You can still start the app
  echo         with "Estimate Builder.bat" in the folder above.
) else (
  echo         done.
)

echo.
echo   =================================================
echo    Ready. Starting Estimate Builder...
echo   =================================================
echo.
echo   Your browser will open in a moment.
echo   Leave the window that appears open while you work;
echo   closing it quits the app.
echo.

start "" "%ROOT%\Estimate Builder.bat"
timeout /t 3 >nul
endlocal
exit /b 0
