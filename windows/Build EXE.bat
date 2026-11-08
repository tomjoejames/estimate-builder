@echo off
rem ===========================================================================
rem  Estimate Builder - build a Windows .exe
rem
rem  Double-click this on a Windows PC. It produces, next to the app folder:
rem
rem    build\Estimate Builder\Estimate Builder.exe   double-click to run
rem    build\Estimate Builder\runtime\node\          the Node runtime
rem    build\Estimate Builder\app\                   the application
rem    build\Estimate Builder.zip                    all of the above, zipped
rem
rem  That folder is self-contained: it carries its own Node runtime, so it runs
rem  on a PC with nothing installed. Copy the whole folder (or the zip) across.
rem
rem  Nothing needs to be installed to build it - the C# compiler used is part of
rem  the .NET Framework that ships with Windows.
rem ===========================================================================

setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

for %%I in ("%~dp0..") do set "ROOT=%%~fI"
set "APPDIR=%ROOT%\app"
set "OUT=%ROOT%\build\Estimate Builder"
set "RUNTIME=%OUT%\runtime\node"

echo.
echo   =================================================
echo    Estimate Builder  --  building the .exe
echo   =================================================
echo.

if not exist "%APPDIR%\server.js" (
  echo   Could not find the application files at:
  echo     %APPDIR%\server.js
  echo.
  echo   Keep this script inside the "windows" folder of the
  echo   Estimate Builder folder.
  echo.
  pause
  exit /b 1
)

rem --- 1. find the C# compiler ----------------------------------------------
echo   [1/5] Looking for the C# compiler...
set "CSC="
for %%V in (v4.0.30319 v3.5 v2.0.50727) do (
  if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework64\%%V\csc.exe" set "CSC=%WINDIR%\Microsoft.NET\Framework64\%%V\csc.exe"
  if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework\%%V\csc.exe"   set "CSC=%WINDIR%\Microsoft.NET\Framework\%%V\csc.exe"
)
if not defined CSC (
  echo         Not found.
  echo.
  echo   The .NET Framework's C# compiler could not be located. It is normally
  echo   part of Windows. You can enable it in:
  echo     Control Panel  ^>  Programs and Features  ^>  Turn Windows features
  echo     on or off  ^>  .NET Framework 3.5 / 4.x
  echo.
  echo   The app still runs without an .exe - use "Estimate Builder.bat".
  echo.
  pause
  exit /b 1
)
echo         %CSC%

rem --- 2. clean output -------------------------------------------------------
echo.
echo   [2/5] Preparing the output folder...
if exist "%OUT%" rmdir /s /q "%OUT%"
mkdir "%OUT%" 2>nul
echo         %OUT%

rem --- 3. compile ------------------------------------------------------------
echo.
echo   [3/5] Compiling Estimate Builder.exe...
"%CSC%" /nologo /target:exe /optimize+ /platform:anycpu /out:"%OUT%\Estimate Builder.exe" "%~dp0launcher.cs"
if errorlevel 1 (
  echo         Compilation failed.
  echo.
  pause
  exit /b 1
)
echo         done.

rem --- 4. copy the app and fetch the runtime ---------------------------------
echo.
echo   [4/5] Adding the application and the Node runtime...
robocopy "%APPDIR%" "%OUT%\app" /E /NFL /NDL /NJH /NJS /NP >nul
if errorlevel 8 (
  echo         Could not copy the application files.
  pause
  exit /b 1
)

rem The runtime is downloaded fresh so the result runs on a PC with no Node.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0_get-node.ps1" -Target "%RUNTIME%" -ForceDownload >nul
if errorlevel 1 (
  echo.
  echo   Could not obtain the Node runtime, so the .exe would not be
  echo   self-contained. The .exe has still been built and will use a Node
  echo   already installed on the PC that runs it.
  echo.
) else (
  echo         runtime bundled.
)

rem --- 5. zip ----------------------------------------------------------------
echo.
echo   [5/5] Zipping...
powershell -NoProfile -ExecutionPolicy Bypass -Command "Compress-Archive -Path '%OUT%' -DestinationPath '%ROOT%\build\Estimate Builder.zip' -Force"
if errorlevel 1 (
  echo         Could not create the zip - the folder itself is ready to copy.
) else (
  echo         %ROOT%\build\Estimate Builder.zip
)

echo.
echo   =================================================
echo    Done.
echo   =================================================
echo.
echo   Run it:   "%OUT%\Estimate Builder.exe"
echo   Share it: the zip above, or the whole folder.
echo.
pause
endlocal
exit /b 0
