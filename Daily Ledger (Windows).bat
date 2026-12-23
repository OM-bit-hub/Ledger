@echo off
setlocal
cd /d "%~dp0"

set "PY_CMD="
set "PY_ARGS="

where python >nul 2>&1
if not errorlevel 1 (
    set "PY_CMD=python"
)

if "%PY_CMD%"=="" (
    where py >nul 2>&1
    if not errorlevel 1 (
        set "PY_CMD=py"
        set "PY_ARGS=-3"
    )
)

if "%PY_CMD%"=="" (
    if exist "%LOCALAPPDATA%\Programs\Python\Python38\python.exe" set "PY_CMD=%LOCALAPPDATA%\Programs\Python\Python38\python.exe"
)
if "%PY_CMD%"=="" (
    if exist "%LOCALAPPDATA%\Programs\Python\Python38-32\python.exe" set "PY_CMD=%LOCALAPPDATA%\Programs\Python\Python38-32\python.exe"
)
if "%PY_CMD%"=="" (
    if exist "C:\Python38\python.exe" set "PY_CMD=C:\Python38\python.exe"
)
if "%PY_CMD%"=="" (
    if exist "C:\Python38-32\python.exe" set "PY_CMD=C:\Python38-32\python.exe"
)

if "%PY_CMD%"=="" (
    echo.
    echo Python 3.8 is required on Windows 7.
    echo Please install Python 3.8.10 from https://www.python.org/downloads/release/python-3810/
    echo During setup, check "Add Python 3.8 to PATH".
    echo.
    pause
    exit /b 1
)

echo Starting Daily Ledger Desktop...
echo Keep this window minimized while using the app, or run "Daily Ledger (Windows Silent).vbs" instead.
if "%PY_ARGS%"=="" (
    "%PY_CMD%" "%~dp0ledger_desktop.py" --port 8787
) else (
    "%PY_CMD%" %PY_ARGS% "%~dp0ledger_desktop.py" --port 8787
)
if errorlevel 1 (
    echo.
    echo Daily Ledger could not start. Please see the error above.
    pause
)
