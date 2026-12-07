@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"
title ThreadsAutoPoster - Muse Multi-Pane Monitor

if not exist "muse_monitor_app.py" goto err_no_app
if not exist "muse_core\isolated_pane_worker.py" goto err_no_core

set "PY_EXE="
set "PY_ARGS="
set "FALLBACK_EXE="
set "FALLBACK_ARGS="

:: Pass 1: Prefer a Python that ALREADY has PySide6 + QtWebEngineWidgets + openpyxl
call :try_py python ""
if defined PY_EXE goto launch_app
call :try_py py "-3"
if defined PY_EXE goto launch_app

for %%V in (312 311 313 310) do (
    if exist "%LOCALAPPDATA%\Programs\Python\Python%%V\python.exe" (
        call :try_py "%LOCALAPPDATA%\Programs\Python\Python%%V\python.exe" ""
        if defined PY_EXE goto launch_app
    )
    if exist "%ProgramFiles%\Python%%V\python.exe" (
        call :try_py "%ProgramFiles%\Python%%V\python.exe" ""
        if defined PY_EXE goto launch_app
    )
)

:: Pass 2: Use first working Python and auto-install PySide6 + openpyxl
if not defined FALLBACK_EXE goto err_no_python
set "PY_EXE=%FALLBACK_EXE%"
set "PY_ARGS=%FALLBACK_ARGS%"

echo [INFO] Python: %PY_EXE% %PY_ARGS%
echo [INFO] Installing PySide6 and openpyxl (first run may take 1-2 min)...
"%PY_EXE%" %PY_ARGS% -m pip install --upgrade PySide6 openpyxl
if !errorlevel! neq 0 (
    "%PY_EXE%" %PY_ARGS% -m pip install --user --upgrade PySide6 openpyxl
)

"%PY_EXE%" %PY_ARGS% -c "import PySide6, PySide6.QtWebEngineWidgets, openpyxl" >nul 2>&1
if !errorlevel! neq 0 (
    echo [ERROR] Failed to import PySide6 / QtWebEngineWidgets / openpyxl.
    echo Please run 0_Python環境セットアップ.bat or check your Python version (3.10 - 3.13 recommended).
    pause
    exit /b 1
)

:launch_app
set "QTWEBENGINE_DISABLE_SANDBOX=1"
set "PYTHONUTF8=1"
set "PYW_EXE="
set "PYW_ARGS="

if /i "%PY_EXE%"=="py" goto try_pyw
if /i "%PY_EXE%"=="python" goto try_pythonw

set "CAND_PYW=%PY_EXE:python.exe=pythonw.exe%"
if exist "%CAND_PYW%" set "PYW_EXE=%CAND_PYW%"
if defined PYW_EXE goto launch_gui
goto launch_fallback

:try_pyw
pyw -3 -c "import sys" >nul 2>&1
if !errorlevel! neq 0 goto launch_fallback
set "PYW_EXE=pyw"
set "PYW_ARGS=-3"
goto launch_gui

:try_pythonw
pythonw -c "import sys" >nul 2>&1
if !errorlevel! neq 0 goto launch_fallback
set "PYW_EXE=pythonw"
set "PYW_ARGS="
goto launch_gui

:launch_gui
start "" "%PYW_EXE%" %PYW_ARGS% "muse_monitor_app.py"
exit /b 0

:launch_fallback
start "" /MIN "%PY_EXE%" %PY_ARGS% "muse_monitor_app.py"
exit /b 0

:try_py
set "_C_EXE=%~1"
set "_C_ARGS=%~2"
"%_C_EXE%" %_C_ARGS% -c "import sys" >nul 2>&1
if !errorlevel! neq 0 exit /b 0
if not defined FALLBACK_EXE (
    set "FALLBACK_EXE=%_C_EXE%"
    set "FALLBACK_ARGS=%_C_ARGS%"
)
"%_C_EXE%" %_C_ARGS% -c "import PySide6, PySide6.QtWebEngineWidgets, openpyxl" >nul 2>&1
if !errorlevel! equ 0 (
    set "PY_EXE=%_C_EXE%"
    set "PY_ARGS=%_C_ARGS%"
)
exit /b 0

:err_no_app
echo [ERROR] muse_monitor_app.py not found in current folder.
pause
exit /b 1

:err_no_core
echo [ERROR] muse_core\isolated_pane_worker.py not found.
echo Please extract the full package ZIP including muse_core folder.
pause
exit /b 1

:err_no_python
echo [ERROR] Python 3 not found. Please run 0_Python環境セットアップ.bat or install Python 3.11 / 3.12 first.
pause
exit /b 1
