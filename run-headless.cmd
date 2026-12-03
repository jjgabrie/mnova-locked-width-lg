@echo off
rem applyLockedWidthLG - applies spectrum 0's Width + L/G to all other spectra,
rem works on ANY .mnova file. Drag & drop a file onto this window, or type a path,
rem then press Enter.
echo.
echo ================================================================================
echo   Apply Locked Width + L/G  (spectrum 0 = reference template)
echo ================================================================================
echo.
if not exist "C:\MnovaTools" mkdir "C:\MnovaTools" >nul 2>&1
set "docpath="
set /p "docpath=Drop the .mnova file here (or type its path) and press Enter: "
if "%docpath%"=="" (
    echo No .mnova file given - nothing to do.
    pause
    exit /b 1
)
rem Strip outer quotes if the drag&drop provided them, then normalise backslashes.
setlocal enabledelayedexpansion
if "!docpath:~0,1!"=="/" set "docpath=!docpath:~1!"
set "docpath=%docpath:/=\%"
echo %docpath%> "C:\MnovaTools\applyLockedWidthLG_target.txt"
endlocal
echo.
echo Closing any running Mnova first...
taskkill /IM MestReNova.exe /F >nul 2>&1
timeout /t 2 /nobreak >nul
echo Processing %docpath% ...
"C:\Program Files\Mestrelab Research S.L\MestReNova\MestReNova.exe" --nogui -w --sf applyLockedWidthLGHeadless
echo.
echo Finished. Results saved back into %docpath%
echo Log: C:\MnovaTools\applyLockedWidthLG_log.txt
pause