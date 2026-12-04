@echo off
setlocal
chcp 65001 >nul
set "PYTHONIOENCODING=utf-8"
title Battery analysis - complete run

rem ============================================================================
rem  run_alles.bat  -  battery analysis -> sizing sweep -> customer report
rem
rem  Location : main folder "17 Batterieanalyse"
rem  Start    : drag Inputs_<Name>.xlsx onto this file OR double-click it.
rem             On double-click: [1] create a new project or
rem                              [2] run an existing inputs file.
rem
rem  New project: creates "01 Durchgefuehrte Analysen\YYYY-MM <Name>\", copies the
rem  templates into it, opens them for editing and then continues with the run.
rem
rem  Report language: asked at the start, German (DE) or French (FR).
rem
rem  Project folder (folder of the inputs file):
rem    Inputs_<Name>.xlsx                       input
rem    kunde_<Name>.json                        customer data, created from the template if missing
rem    Kundenbericht_<Name>.pdf + _QA.txt       customer report in German
rem    Kundenbericht_<Name>_FR.pdf + _QA.txt    customer report in French
rem    Output\                                  Bericht_, Ergebnis_, Sweep_ ... from the calculations
rem ============================================================================

set "ROOT=%~dp0"
set "CODE=%ROOT%05 Code"
set "SETUP=%ROOT%06 Setup"
rem Master data (SwissIX, Solar_RMP, SRL market prices), shared by all projects
set "BATTERIE_STAMMDATEN_DIR=%ROOT%03 Stammdaten"
set "VORLAGE=%ROOT%02 Vorlagen\kunde_vorlage.json"

echo.
echo  =====================================================
echo   Battery analysis  -  complete run
echo  =====================================================
echo.

for %%D in ("run_battery_analysis.py" "battery_sizing.py" "fleco_kundenreport.py") do (
    if not exist "%CODE%\%%~D" (
        echo [ERROR] "%CODE%\%%~D" not found.
        goto :ende
    )
)
if not exist "%SETUP%\conda_aktivieren.bat" (
    echo [ERROR] "%SETUP%\conda_aktivieren.bat" not found.
    goto :ende
)

call "%SETUP%\conda_aktivieren.bat"
if errorlevel 1 goto :ende

rem ---- Check packages for customer report and PV site profile BEFORE the long run ------
python -c "import reportlab, pdfplumber, pvlib" >nul 2>nul
if not errorlevel 1 goto :pakete_ok
echo.
echo [NOTE] Python packages missing for the customer report or PV site profile: reportlab, pdfplumber, pvlib
choice /C YN /M "Install them into the environment now"
if errorlevel 2 goto :ende
python -m pip install reportlab pdfplumber pvlib
python -c "import reportlab, pdfplumber, pvlib" >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Installation failed. Please run in the Anaconda Prompt:
    echo         conda activate batterieanalyse
    echo         pip install reportlab pdfplumber pvlib
    goto :ende
)
echo [OK] Packages installed.
:pakete_ok

rem ------------------------------------------------------------ Inputs file ---
set "INPUT=%~1"
if defined INPUT goto :input_da
echo.
echo   [1] Create a new project
echo   [2] Run an existing inputs file
echo.
choice /C 12 /M "Selection"
if errorlevel 2 goto :frage_input
goto :neues_projekt
:frage_input
echo.
echo Drag the inputs file into this window and press Enter:
set /p "INPUT=> "
:input_da
if not defined INPUT (
    echo [ERROR] No file path given.
    goto :ende
)
set "INPUT=%INPUT:"=%"
if not exist "%INPUT%" (
    echo [ERROR] File not found: "%INPUT%"
    goto :ende
)
for %%F in ("%INPUT%") do set "DIR=%%~dpF"
for %%F in ("%INPUT%") do set "BASE=%%~nF"
set "NAME=%BASE%"
if /i "%BASE:~0,7%"=="Inputs_" set "NAME=%BASE:~7%"

set "KUNDE=%DIR%kunde_%NAME%.json"

echo.
echo  Project : %NAME%
echo  Folder  : %DIR%
echo.

rem ---- Report language (asked first, so the rest runs without interruption) --
choice /C DF /M "Customer report language: [D] German  [F] French"
if errorlevel 2 (
    set "REPORT_LANG=FR"
    set "OUT=%DIR%Kundenbericht_%NAME%_FR.pdf"
    set "QA=%DIR%Kundenbericht_%NAME%_FR_QA.txt"
) else (
    set "REPORT_LANG=DE"
    set "OUT=%DIR%Kundenbericht_%NAME%.pdf"
    set "QA=%DIR%Kundenbericht_%NAME%_QA.txt"
)
echo [INFO] Customer report in %REPORT_LANG%.
echo.

rem ---- Do not run templates directly, make sure the Output folder exists ------
echo "%DIR%" | findstr /I /L /C:"02 Vorlagen" >nul
if not errorlevel 1 (
    echo [ERROR] The file is in the folder "02 Vorlagen".
    echo         Please do not run templates directly. Create a new project with
    echo         run_alles.bat and option [1].
    goto :ende
)
if not exist "%DIR%Output" (
    mkdir "%DIR%Output"
    echo [INFO] Output folder created.
)

rem ------------------------------------- Customer data before the calculations ---
if exist "%KUNDE%" goto :kunde_da
if not exist "%VORLAGE%" (
    echo [ERROR] Neither "%KUNDE%" nor the template "%VORLAGE%" was found.
    goto :ende
)
copy "%VORLAGE%" "%KUNDE%" >nul
echo [INFO] kunde_%NAME%.json was created from the template and is now opened.
echo        Fill in client, project, site and date, save and close Notepad.
echo        The run then continues automatically.
start /wait notepad "%KUNDE%"
:kunde_da
rem ---- Check the customer JSON for format errors before the calculations ------
:kunde_pruefen
python -c "import sys;sys.path.insert(0,sys.argv[1]);import fleco_kundenreport as f;f.lade_kunden_json(sys.argv[2])" "%CODE%" "%KUNDE%"
if not errorlevel 1 goto :kunde_ok
echo.
choice /C YN /M "Correct the customer JSON in Notepad now"
if errorlevel 2 goto :ende
start /wait notepad "%KUNDE%"
goto :kunde_pruefen
:kunde_ok

rem --------------------------------------------------------------- Run --------
choice /C YN /M "1) Recalculate battery analysis"
set "DO_ANA=%errorlevel%"
choice /C YN /M "2) Recalculate sizing sweep (takes considerably longer)"
set "DO_SWEEP=%errorlevel%"
echo.

for /f %%T in ('python -c "import time;print(int(time.time()))"') do set "START=%%T"
cd /d "%CODE%"

if "%DO_ANA%"=="2" goto :nach_ana
echo ---- Step 1: Battery analysis ----------------------------------------------
python run_battery_analysis.py "%INPUT%"
if errorlevel 1 (
    echo [ERROR] Battery analysis failed. Run aborted.
    goto :ende
)
:nach_ana
call :finde_datei "Bericht_%NAME%.pdf" BERICHT
if not defined BERICHT (
    echo [ERROR] Bericht_%NAME%.pdf not found. Please run the battery analysis.
    goto :ende
)
if "%DO_ANA%"=="1" (
    call :pruefe_neu "%BERICHT%" "Battery analysis"
    if errorlevel 1 goto :ende
)

if "%DO_SWEEP%"=="2" goto :nach_sweep
echo.
echo ---- Step 2: Sizing sweep ---------------------------------------------------
python battery_sizing.py "%INPUT%"
rem Exit code 3 = sweep skipped on purpose (fixed investment, option 1) -> report without sweep
if errorlevel 3 if not errorlevel 4 (
    set "SWEEP="
    goto :schritt3
)
if errorlevel 1 (
    echo [ERROR] Sizing sweep failed. Run aborted.
    goto :ende
)
:nach_sweep
call :finde_datei "Sweep_%NAME%.pdf" SWEEP
if "%DO_SWEEP%"=="1" (
    call :pruefe_neu "%SWEEP%" "Sizing sweep"
    if errorlevel 1 goto :ende
)

:schritt3
echo.
echo ---- Step 3: Customer report ------------------------------------------------
if defined SWEEP goto :mit_sweep
echo [INFO] No sweep available, report without the sizing chapter.
python fleco_kundenreport.py --bericht "%BERICHT%" --kunde "%KUNDE%" --out "%OUT%" --lang %REPORT_LANG%
goto :nach_bericht
:mit_sweep
echo [INFO] Sweep found, sizing chapter is included.
python fleco_kundenreport.py --bericht "%BERICHT%" --sweep "%SWEEP%" --kunde "%KUNDE%" --out "%OUT%" --lang %REPORT_LANG%
:nach_bericht
if errorlevel 1 (
    echo [ERROR] Customer report could not be created.
    goto :ende
)

rem ------------------------------------------------------- Release check ------
echo.
findstr /L /C:"[!! ]" "%QA%" >nul
if errorlevel 1 goto :qa_ok
echo  *****************************************************************
echo   ATTENTION: open points. Check the report before sending it:
echo  *****************************************************************
findstr /L /C:"[!! ]" "%QA%"
goto :qa_fertig
:qa_ok
echo [OK] All plausibility checks passed.
:qa_fertig
echo.
echo Done: "%OUT%"
start "" "%OUT%"
goto :ende

rem ------------------------------------------------------------------------------
rem  :finde_datei <file name> <variable>  ->  searches "Output\" and the project
rem  folder, sets the variable to the newest file found (otherwise empty).
rem ------------------------------------------------------------------------------
:finde_datei
set "%~2="
for /f "delims=" %%P in ('python -c "import os,sys;c=[p for p in sys.argv[1:] if os.path.exists(p)];c and print(max(c,key=os.path.getmtime))" "%DIR%Output\%~1" "%DIR%%~1"') do set "%~2=%%P"
exit /b 0

rem ------------------------------------------------------------------------------
rem  :pruefe_neu <file> <step>  ->  errorlevel 1 if the file is missing or was not
rem  written in this run. Prevents reports based on old data.
rem ------------------------------------------------------------------------------
:pruefe_neu
python -c "import os,sys;p=sys.argv[1];sys.exit(0 if os.path.exists(p) and os.path.getmtime(p)>=int(sys.argv[2])-5 else 1)" "%~1" %START%
if errorlevel 1 (
    echo [ERROR] %~2: "%~1" was not recreated. Run aborted.
    exit /b 1
)
echo [OK] %~2 finished.
exit /b 0

rem ------------------------------------------------------------------------------
rem  :neues_projekt  ->  create project folder with templates
rem ------------------------------------------------------------------------------
:neues_projekt
rem Find the analyses folder via wildcard (avoids the umlaut in the script)
set "ANALYSEN="
for /d %%A in ("%ROOT%01 *") do if not defined ANALYSEN set "ANALYSEN=%%~fA"
if not defined ANALYSEN (
    echo [ERROR] Folder "01 ..." for the analyses not found.
    goto :ende
)

echo.
set "PNAME="
set /p "PNAME=Project name, e.g. Meccano: "
if not defined PNAME (
    echo [ERROR] No project name given.
    goto :ende
)
set "FNAME=%PNAME: =_%"

rem ---- Select the inputs template: choose by number if there are several ----
set "INPUTS_VORLAGE="
set "N=0"
echo.
echo Inputs templates in "02 Vorlagen":
for %%V in ("%ROOT%02 Vorlagen\Inputs*.xlsx") do (
    set /a N+=1
    call set "VL_%%N%%=%%~fV"
    call echo   [%%N%%] %%~nxV
)
if "%N%"=="0" goto :vorlage_gewaehlt
if "%N%"=="1" (
    set "INPUTS_VORLAGE=%VL_1%"
    goto :vorlage_gewaehlt
)
set "WAHL="
set /p "WAHL=Template number: "
if defined WAHL call set "INPUTS_VORLAGE=%%VL_%WAHL%%%"
if not defined INPUTS_VORLAGE (
    echo [ERROR] Invalid selection.
    goto :ende
)
:vorlage_gewaehlt
for /f %%M in ('python -c "import datetime;print(datetime.date.today().isoformat()[:7])"') do set "MONAT=%%M"
set "PDIR=%ANALYSEN%\%MONAT% %PNAME%"

if exist "%PDIR%" (
    echo [ERROR] The project folder already exists:
    echo         "%PDIR%"
    goto :ende
)
mkdir "%PDIR%"
mkdir "%PDIR%\Output"
copy "%VORLAGE%" "%PDIR%\kunde_%FNAME%.json" >nul
if defined INPUTS_VORLAGE (
    copy "%INPUTS_VORLAGE%" "%PDIR%\Inputs_%FNAME%.xlsx" >nul
) else (
    echo [WARNING] No inputs template "02 Vorlagen\Inputs*.xlsx" found.
    echo           Please put Inputs_%FNAME%.xlsx into the project folder yourself.
)

rem Pre-fill project name and today's date in the customer data (English or German template)
python -c "import json,sys,datetime;p=sys.argv[1];d=json.load(open(p,encoding='utf-8'));en='projekt' not in d;d.setdefault('project' if en else 'projekt',{})['name' if en else 'bezeichnung']=sys.argv[2];d['report_date' if en else 'bericht_datum']=datetime.date.today().strftime('%%d.%%m.%%Y');json.dump(d,open(p,'w',encoding='utf-8'),ensure_ascii=False,indent=2)" "%PDIR%\kunde_%FNAME%.json" "%PNAME%"

echo.
echo [OK] Project folder created:
echo      "%PDIR%"
if not exist "%PDIR%\Inputs_%FNAME%.xlsx" (
    echo.
    echo Please put Inputs_%FNAME%.xlsx into the project folder and then
    echo drag the file onto run_alles.bat.
    start "" "%PDIR%"
    goto :ende
)
start "" notepad "%PDIR%\kunde_%FNAME%.json"
start "" "%PDIR%\Inputs_%FNAME%.xlsx"

:warte_ausfuellen
echo.
echo  -----------------------------------------------------------------
echo   Now fill in and SAVE:
echo     - kunde_%FNAME%.json   in Notepad  - client, site, contact
echo     - Inputs_%FNAME%.xlsx  in Excel    - parameters and time series
echo   Then close Excel and press any key here.
echo   The calculation starts automatically.
echo  -----------------------------------------------------------------
pause >nul
if exist "%PDIR%\~$*.xlsx" (
    echo [NOTE] The inputs file is still open in Excel.
    echo        Please save and close Excel.
    goto :warte_ausfuellen
)
set "INPUT=%PDIR%\Inputs_%FNAME%.xlsx"
goto :input_da

:ende
echo.
pause
endlocal
