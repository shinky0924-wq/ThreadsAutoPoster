@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Threads APIAI Standalone

set "LOG_FILE=%~dp0launch_error.log"

echo ============================================================ >> "%LOG_FILE%"
echo Launch attempt (%DATE% %TIME%) in %CD% >> "%LOG_FILE%"

set "PY_EXE="
set "PY_ARG="

for %%P in (
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
    "C:\Python313\python.exe"
    "C:\Python312\python.exe"
    "C:\Python311\python.exe"
    "C:\Python310\python.exe"
) do (
    if not defined PY_EXE (
        if exist "%%~P" (
            "%%~P" -c "import openpyxl, tkinter" >nul 2>&1
            if not errorlevel 1 set "PY_EXE=%%~P"
        )
    )
)

if defined PY_EXE goto :RUN_APP

py -3 -c "import openpyxl, tkinter" >nul 2>&1
if not errorlevel 1 (
    set "PY_EXE=py"
    set "PY_ARG=-3"
    goto :RUN_APP
)

python -c "import openpyxl, tkinter" >nul 2>&1
if not errorlevel 1 (
    set "PY_EXE=python"
    goto :RUN_APP
)

echo [ERROR] Python with openpyxl+tkinter was not found.
echo [ERROR] Python with openpyxl+tkinter was not found. >> "%LOG_FILE%"
echo Please run 0_setup bat first and check setup_log.txt.
echo.
pause
exit /b 1

:RUN_APP
echo Launching with: "%PY_EXE%" %PY_ARG% threads_apiai_app.py
echo Launching with: "%PY_EXE%" %PY_ARG% threads_apiai_app.py >> "%LOG_FILE%"
"%PY_EXE%" %PY_ARG% "threads_apiai_app.py" 2>> "%LOG_FILE%"
set "APP_ERR=%ERRORLEVEL%"

if not "%APP_ERR%"=="0" (
    echo.
    echo [ERROR] App exited with error code %APP_ERR%.
    echo See launch_error.log for details:
    echo ------------------------------------------------------------
    type "%LOG_FILE%"
    echo ------------------------------------------------------------
    pause
)
endlocal
