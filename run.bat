@echo off
REM ============================================================
REM  Budie — Double-click launcher (run from source)
REM  Usage: double-click run.bat
REM  - Auto-detects Python (local .venv first, then system python)
REM  - Installs dependencies on first run if missing
REM  - Launches the overlay WITHOUT a console window (pythonw)
REM ============================================================
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "PYTHON="
set "PYTHONW="

REM 1) Prefer the project virtual environment ONLY if it actually runs here
if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
    if !errorlevel! equ 0 (
        set "PYTHON=%~dp0.venv\Scripts\python.exe"
        set "PYTHONW=%~dp0.venv\Scripts\pythonw.exe"
        goto :python_found
    ) else (
        echo [Budie] WARNING: .venv exists but is broken or from another machine. Falling back to system Python...
    )
)

REM 2) Fall back to a working system Python (skip Microsoft Store stub aliases)
for /f "delims=" %%i in ('where python 2^>nul') do (
    echo %%i | findstr /I "WindowsApps" >nul
    if errorlevel 1 (
        "%%i" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
        if !errorlevel! equ 0 (
            set "PYTHON=%%i"
            set "PYTHONW=%%~dpipythonw.exe"
            goto :python_found
        )
    )
)

REM 3) Check py launcher and common Windows Python install directories
py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
if !errorlevel! equ 0 (
    for /f "delims=" %%i in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do (
        set "PYTHON=%%i"
        set "PYTHONW=%%~dpipythonw.exe"
        goto :python_found
    )
)
if exist "%LOCALAPPDATA%\Python\bin\python.exe" (
    "%LOCALAPPDATA%\Python\bin\python.exe" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
    if !errorlevel! equ 0 (
        set "PYTHON=%LOCALAPPDATA%\Python\bin\python.exe"
        set "PYTHONW=%LOCALAPPDATA%\Python\bin\pythonw.exe"
        goto :python_found
    )
)
for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*" "%ProgramFiles%\Python3*" "C:\Python3*") do (
    if exist "%%D\python.exe" (
        "%%D\python.exe" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
        if !errorlevel! equ 0 (
            set "PYTHON=%%D\python.exe"
            set "PYTHONW=%%D\pythonw.exe"
            goto :python_found
        )
    )
)
:python_found

if not defined PYTHON (
    echo.
    echo [Budie] ERROR: Python not found.
    echo Please install Python 3.10+ from https://www.python.org/downloads/
    echo and make sure "Add Python to PATH" is checked during installation.
    echo.
    pause
    exit /b 1
)

echo [Budie] Using Python: %PYTHON%

REM 3) Check whether dependencies are installed; install if missing
"%PYTHON%" -c "import PyQt6" >nul 2>&1
if errorlevel 1 (
    echo [Budie] First run — installing dependencies...
    "%PYTHON%" -m pip install --upgrade pip
    "%PYTHON%" -m pip install -r "%~dp0requirements.txt"
    if errorlevel 1 (
        echo.
        echo [Budie] ERROR: Failed to install dependencies.
        pause
        exit /b 1
    )
)

REM 4) Launch the app with pythonw.exe (no console window)
echo [Budie] Launching overlay...
if defined PYTHONW if exist "%PYTHONW%" (
    start "" "%PYTHONW%" "%~dp0src\main.py"
) else (
    REM Fallback: use python.exe (a console window will briefly appear)
    start "" "%PYTHON%" "%~dp0src\main.py"
)

exit /b 0
