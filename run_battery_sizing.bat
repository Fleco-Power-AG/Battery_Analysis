@echo off
setlocal
chcp 65001 >nul
title Battery analysis - sizing sweep

rem ============================================================================
rem  Location : main folder "17 Batterieanalyse"
rem  Start    : drag Inputs_<Name>.xlsx onto this file OR double-click it and
rem             drag the file into the window.
rem  Results are written to the subfolder "Output" next to the inputs file.
rem ============================================================================

set "ROOT=%~dp0"
set "CODE=%ROOT%05 Code"
set "SETUP=%ROOT%06 Setup"
rem Master data (SwissIX, Solar_RMP, SRL market prices), shared by all projects
set "BATTERIE_STAMMDATEN_DIR=%ROOT%03 Stammdaten"
set "SKRIPT=battery_sizing.py"

echo === Battery analysis: sizing sweep ===
echo.

if not exist "%CODE%\%SKRIPT%" (
    echo [ERROR] "%CODE%\%SKRIPT%" not found.
    echo         Is this file in the main folder next to "05 Code"?
    goto :ende
)
if not exist "%SETUP%\conda_aktivieren.bat" (
    echo [ERROR] "%SETUP%\conda_aktivieren.bat" not found.
    goto :ende
)

call "%SETUP%\conda_aktivieren.bat"
if errorlevel 1 goto :ende

rem ---- Inputs file: drag and drop onto the icon or into the window ----------
set "INPUT_FILE=%~1"
if defined INPUT_FILE goto :input_da
echo.
echo Drag the inputs file into this window and press Enter:
set /p "INPUT_FILE=> "
:input_da
if not defined INPUT_FILE (
    echo [ERROR] No file path given.
    goto :ende
)
set "INPUT_FILE=%INPUT_FILE:"=%"
if not exist "%INPUT_FILE%" (
    echo [ERROR] File not found: "%INPUT_FILE%"
    goto :ende
)
for %%F in ("%INPUT_FILE%") do set "INPUT_DIR=%%~dpF"

rem ---- Do not run templates directly, make sure the Output folder exists -----
echo "%INPUT_DIR%" | findstr /I /L /C:"02 Vorlagen" >nul
if not errorlevel 1 (
    echo [ERROR] The file is in the folder "02 Vorlagen".
    echo         Please do not run templates directly. Create a new project with
    echo         run_alles.bat and option [1].
    goto :ende
)
if not exist "%INPUT_DIR%Output" (
    mkdir "%INPUT_DIR%Output"
    echo [INFO] Output folder created.
)

echo.
echo Starting %SKRIPT% with:
echo   %INPUT_FILE%
echo.
echo NOTE: The sweep runs a full optimisation for every battery size and
echo       C-rate and takes considerably longer than a single run.
echo.

cd /d "%CODE%"
python "%SKRIPT%" "%INPUT_FILE%"
if errorlevel 3 if not errorlevel 4 (
    echo.
    echo === Sweep skipped ^(fixed investment, option 1^). ===
    goto :ende
)
if errorlevel 1 (
    echo.
    echo === ERROR during execution, see messages above. ===
) else (
    echo.
    echo === Done. Results are in the subfolder "Output" of the inputs file. ===
)

:ende
echo.
pause
endlocal
