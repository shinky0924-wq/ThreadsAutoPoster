@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Threads APIAI Setup

set "LOG_FILE=%~dp0setup_log.txt"

echo ============================================================ > "%LOG_FILE%"
echo Threads APIAI Setup Log (%DATE% %TIME%) >> "%LOG_FILE%"
echo Working Dir: %CD% >> "%LOG_FILE%"
echo ============================================================ >> "%LOG_FILE%"

echo ============================================================
echo   Threads APIAI Standalone - Initial Setup
echo   Log file: %LOG_FILE%
echo ============================================================
echo.

set "PY_EXE="
set "PY_ARG="

echo [Step 1/3] Searching for a working Python 3...
echo [Step 1/3] Searching for a working Python 3... >> "%LOG_FILE%"

for %%P in (
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
    "C:\Python313\python.exe"
    "C:\Python312\python.exe"
    "C:\Python311\python.exe"
    "C:\Python310\python.exe"
    "%ProgramFiles%\Python313\python.exe"
    "%ProgramFiles%\Python312\python.exe"
    "%ProgramFiles%\Python311\python.exe"
) do (
    if not defined PY_EXE (
        if exist "%%~P" (
            echo   Testing: %%~P >> "%LOG_FILE%"
            "%%~P" -c "import sys; print(sys.version)" >> "%LOG_FILE%" 2>&1
            if not errorlevel 1 (
                set "PY_EXE=%%~P"
            )
        )
    )
)

if defined PY_EXE goto :FOUND_PY

echo   Testing: py -3 >> "%LOG_FILE%"
py -3 -c "import sys; print(sys.executable, sys.version)" >> "%LOG_FILE%" 2>&1
if not errorlevel 1 (
    set "PY_EXE=py"
    set "PY_ARG=-3"
    goto :FOUND_PY
)

echo   Testing: python (PATH) >> "%LOG_FILE%"
python -c "import sys; print(sys.executable, sys.version)" >> "%LOG_FILE%" 2>&1
if not errorlevel 1 (
    set "PY_EXE=python"
    goto :FOUND_PY
)

echo.
echo [WARN] Working Python 3 was NOT found on this PC.
echo [WARN] Working Python 3 was NOT found on this PC. >> "%LOG_FILE%"
echo Attempting automatic install via winget...
echo Attempting automatic install via winget... >> "%LOG_FILE%"

where winget >> "%LOG_FILE%" 2>&1
if errorlevel 1 (
    echo [ERROR] winget is not available. Please install Python 3.12 from https://www.python.org/downloads/
    echo [ERROR] winget is not available. >> "%LOG_FILE%"
    goto :FAIL_EXIT
)

winget install -e --id Python.Python.3.12 --silent --accept-package-agreements --accept-source-agreements >> "%LOG_FILE%" 2>&1
set "WG_ERR=%ERRORLEVEL%"
echo winget exit code: %WG_ERR% >> "%LOG_FILE%"

if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
    set "PY_EXE=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    goto :FOUND_PY
)

echo.
echo Python installer finished (code %WG_ERR%).
echo Please close this window and double-click this setup file one more time.
goto :DONE_EXIT

:FOUND_PY
echo.
echo [OK] Found Python: "%PY_EXE%" %PY_ARG%
echo [OK] Found Python: "%PY_EXE%" %PY_ARG% >> "%LOG_FILE%"
"%PY_EXE%" %PY_ARG% --version
"%PY_EXE%" %PY_ARG% --version >> "%LOG_FILE%" 2>&1

echo.
echo [Step 2/3] Checking pip and installing openpyxl...
echo [Step 2/3] Installing openpyxl... >> "%LOG_FILE%"

"%PY_EXE%" %PY_ARG% -m pip --version >> "%LOG_FILE%" 2>&1
if errorlevel 1 (
    echo   pip missing, running ensurepip... >> "%LOG_FILE%"
    "%PY_EXE%" %PY_ARG% -m ensurepip --upgrade >> "%LOG_FILE%" 2>&1
)

"%PY_EXE%" %PY_ARG% -m pip install --upgrade openpyxl >> "%LOG_FILE%" 2>&1
set "PIP_ERR=%ERRORLEVEL%"
echo pip install exit code: %PIP_ERR% >> "%LOG_FILE%"

if not "%PIP_ERR%"=="0" (
    echo [ERROR] pip install openpyxl failed (exit code %PIP_ERR%).
    echo See details below and in setup_log.txt:
    echo ------------------------------------------------------------
    type "%LOG_FILE%"
    echo ------------------------------------------------------------
    goto :FAIL_EXIT
)

echo.
echo [Step 3/3] Verifying openpyxl and tkinter...
echo [Step 3/3] Verifying openpyxl and tkinter... >> "%LOG_FILE%"
"%PY_EXE%" %PY_ARG% -c "import openpyxl, tkinter; print('OK openpyxl', openpyxl.__version__)" >> "%LOG_FILE%" 2>&1
if errorlevel 1 (
    echo [ERROR] Verification failed! Check setup_log.txt:
    echo ------------------------------------------------------------
    type "%LOG_FILE%"
    echo ------------------------------------------------------------
    goto :FAIL_EXIT
)

echo.
echo ============================================================
echo   SUCCESS! Setup completed cleanly.
echo   Log saved to: setup_log.txt
echo   Next: Double-click start_apiai.vbs (or start_apiai.bat)
echo ============================================================
echo [SUCCESS] Setup completed cleanly. >> "%LOG_FILE%"
goto :DONE_EXIT

:FAIL_EXIT
echo.
echo ============================================================
echo   Setup FAILED. Full details are saved in:
echo   %LOG_FILE%
echo ============================================================

:DONE_EXIT
echo.
pause
endlocal
