@echo off
setlocal
set "DEST=%APPDATA%\Mestrelab Research S.L\MestReNova\scripts"

echo.
echo   Mnova script installer
echo   -----------------------
echo   Copies the scripts into:
echo     %DEST%
echo.

if not exist "%DEST%" (
    mkdir "%DEST%" 2>nul
    if not exist "%DEST%" (
        echo   ERROR: could not create "%DEST%"
        echo   Create the folder manually and copy the two .qs files into it.
        echo.
        pause
        exit /b 1
    )
)

copy /Y "%~dp0applyLockedWidthLG.qs" "%DEST%\" >nul
if errorlevel 1 (echo   ERROR copying applyLockedWidthLG.qs) else (echo   installed  applyLockedWidthLG.qs)
copy /Y "%~dp0applyLockedWidthLGFromEnd.qs" "%DEST%\" >nul
if errorlevel 1 (echo   ERROR copying applyLockedWidthLGFromEnd.qs) else (echo   installed  applyLockedWidthLGFromEnd.qs)

echo.
echo   Next: open the two .qs files in a text editor and edit the CONFIG
echo   block near the top (workbook / report file / importer paths).
echo   Then restart Mnova - the scripts appear in the Scripts menu.
echo.
echo   Full instructions: README.md
echo.
pause
