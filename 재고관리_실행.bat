@echo off
setlocal enabledelayedexpansion

set "VENV_NAME=inventory_env"
set "VENV_PATH=%~dp0%VENV_NAME%"
set "APP_PATH=%~dp0app.py"
set "PORT=5001"

echo.
echo  ============================================
echo   Warehouse Inventory System - Starting... [TEST MODE]
echo  ============================================
echo.

REM -- Check virtualenv --
if exist "%VENV_PATH%\Scripts\activate.bat" (
    echo  [1/3] Virtual environment found. OK
) else (
    echo  [1/3] Creating virtual environment...
    py -3.10 -m venv "%VENV_PATH%"
    if errorlevel 1 (
        echo.
        echo  [ERROR] Failed to create virtual environment.
        echo          Please make sure Python 3.10 is installed.
        echo.
        pause
        exit /b 1
    )
    echo  [1/3] Virtual environment created. OK
)

REM -- Activate virtualenv --
call "%VENV_PATH%\Scripts\activate.bat"

REM -- Install required packages --
echo  [2/3] Checking required packages...
pip install flask openpyxl gspread google-auth-oauthlib --quiet --disable-pip-version-check
if errorlevel 1 (
    echo.
    echo  [ERROR] Failed to install packages.
    echo          Please check your internet connection.
    echo.
    pause
    exit /b 1
)
echo  [2/3] Packages ready. OK

REM -- Start Flask server in a new minimized window --
echo  [3/3] Starting server...
start "Inventory Server (Close this window to stop)" /MIN cmd /c "call "%VENV_PATH%\Scripts\activate.bat" && python "%APP_PATH%""

REM -- Wait for server to be ready --
echo.
echo  Waiting for server to start...
timeout /t 3 /nobreak > nul

REM -- Open browser --
start "" "http://127.0.0.1:%PORT%"

echo.
echo  ============================================
echo   Browser opened!  http://127.0.0.1:%PORT%
echo.
echo   To stop the server, close the window
echo   titled "Inventory Server"
echo  ============================================
echo.

timeout /t 5 /nobreak > nul
exit
