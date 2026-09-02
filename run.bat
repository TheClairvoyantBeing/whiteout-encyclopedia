@echo off
setlocal
title Whiteout Survival Automation Launcher

REM Check if command-line argument is provided
if "%1"=="--all" goto RUN_ALL
if "%1"=="1" goto RUN_ALL
if "%1"=="--dashboard" goto RUN_DASHBOARD
if "%1"=="2" goto RUN_DASHBOARD
if "%1"=="--validate" goto RUN_VALIDATE
if "%1"=="3" goto RUN_VALIDATE
if "%1"=="--clean-cache" goto RUN_CLEAN_CACHE
if "%1"=="4" goto RUN_CLEAN_CACHE
if "%1"=="--clean" goto RUN_CLEAN_ALL
if "%1"=="--clean-all" goto RUN_CLEAN_ALL
if "%1"=="5" goto RUN_CLEAN_ALL

:MENU
cls
echo ====================================================================
echo      WHITEOUT SURVIVAL ENCYCLOPEDIA ^& DASHBOARD AUTOMATION
echo ====================================================================
echo.
echo Select an option:
echo   [1] Generate Complete Excel Workbook (.xlsx) ^& Export Data
echo   [2] Launch Interactive Power BI Web Dashboard (Localhost:8080)
echo   [3] Validate Existing Excel Workbook (14-Point Check)
echo   [4] Refresh All Web Data (Clear Cache ^& Re-scrape)
echo   [5] Clean All Generated Files (Reset Repository)
echo   [6] Exit
echo.
set /p opt="Enter option [1-6]: "

if "%opt%"=="1" goto RUN_ALL
if "%opt%"=="2" goto RUN_DASHBOARD
if "%opt%"=="3" goto RUN_VALIDATE
if "%opt%"=="4" goto RUN_CLEAN_CACHE
if "%opt%"=="5" goto RUN_CLEAN_ALL
if "%opt%"=="6" goto EXIT
goto MENU

:RUN_ALL
echo.
echo [1/4] Running Full Automation Pipeline...
python main.py --all
echo.
pause
goto EXIT

:RUN_DASHBOARD
echo.
echo [2/4] Launching Interactive Web Dashboard...
python main.py --dashboard
goto EXIT

:RUN_VALIDATE
echo.
echo [3/4] Running Workbook 14-Point Validation...
python main.py --validate
echo.
pause
goto EXIT

:RUN_CLEAN_CACHE
echo.
echo [4/4] Clearing Cache and Re-scraping Fresh from Wiki...
python main.py --clean-cache
python main.py --all
echo.
pause
goto EXIT

:RUN_CLEAN_ALL
echo.
echo [5/4] Cleaning All Generated Files and Caches...
python main.py --clean-all
echo.
pause
goto EXIT

:EXIT
endlocal
