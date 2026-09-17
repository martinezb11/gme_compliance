@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title GME Weekly Compliance
cls

echo ============================================================
echo  GME WEEKLY COMPLIANCE
echo ============================================================
echo.

set "CONFIG_FILE=%~dp0gme_compliance_config.txt"
set "FOLDER_PATH_gme_compliance="

rem Load the shared GME folder saved during the first run.
if exist "%CONFIG_FILE%" (
    set /p "FOLDER_PATH_gme_compliance="<"%CONFIG_FILE%"
)

rem If this is the first run, or the saved folder no longer exists, ask once.
if not defined FOLDER_PATH_gme_compliance goto CONFIGURE_FOLDER
if not exist "%FOLDER_PATH_gme_compliance%\" goto CONFIGURE_FOLDER
goto FOLDER_READY

:CONFIGURE_FOLDER
echo ONE-TIME SETUP
echo Enter the full path to the shared GME OneDrive folder.
echo This is the folder that contains active.xlsx and hours.xlsx.
echo.
set /p "FOLDER_PATH_gme_compliance=Paste the GME folder path here: "

if not defined FOLDER_PATH_gme_compliance (
    echo.
    echo ERROR: No folder was entered.
    goto FAILED
)

rem Remove quotation marks if the path was pasted with quotes.
set "FOLDER_PATH_gme_compliance=%FOLDER_PATH_gme_compliance:"=%"

if not exist "%FOLDER_PATH_gme_compliance%\" (
    echo.
    echo ERROR: That folder could not be found:
    echo %FOLDER_PATH_gme_compliance%
    echo.
    echo Please run this file again and enter the correct shared GME folder.
    goto FAILED
)

>"%CONFIG_FILE%" echo %FOLDER_PATH_gme_compliance%
echo.
echo Folder saved. You will not need to enter it again on this computer.
echo.

:FOLDER_READY
echo Shared GME folder:
echo %FOLDER_PATH_gme_compliance%
echo.

rem Find Python. Prefer the Windows Python launcher when available.
where py >nul 2>&1
if not errorlevel 1 (
    set "PYTHON_CMD=py -3"
) else (
    where python >nul 2>&1
    if errorlevel 1 (
        echo ERROR: Python 3 could not be found on this computer.
        echo Contact Brian for assistance before continuing.
        goto FAILED
    )
    set "PYTHON_CMD=python"
)

rem Install the small set of required Python packages only if they are missing.
%PYTHON_CMD% -c "import pandas, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Required Python packages are missing. Attempting one-time setup...
    echo.
    %PYTHON_CMD% -m pip install -r "%~dp0requirements.txt"
    if errorlevel 1 (
        echo.
        echo ERROR: Required Python packages could not be installed.
        echo Contact Brian for assistance before continuing.
        goto FAILED
    )
    echo.
)

echo Starting compliance generator...
echo.
%PYTHON_CMD% "%~dp0work_hours_compliance_generator.py"

if errorlevel 1 goto FAILED

echo.
echo ============================================================
echo  SUCCESS
echo ============================================================
echo Weekly compliance processing completed successfully.
echo You may now continue to the Power Automate flow.
echo.
pause
exit /b 0

:FAILED
echo.
echo ============================================================
echo  FAILED - DO NOT RUN THE POWER AUTOMATE EMAIL FLOW
echo ============================================================
echo The weekly compliance process did not finish successfully.
echo Review the message above or contact Brian for assistance.
echo.
pause
exit /b 1
