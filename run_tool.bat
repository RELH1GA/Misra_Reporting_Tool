@echo off
setlocal
cd /d "%~dp0"

title MISRA Rating Tool - Prerequisite Check

echo ============================================
echo   MISRA Rating Tool v3.0
echo   System Prerequisite Validation
echo ============================================
echo.

REM Check Python availability
echo [1/4] Checking Python installation...

python --version >nul 2>&1

if errorlevel 1 (
    echo ERROR: Python is not installed or not available in PATH.
    goto ERROR_EXIT
)

echo Python detected.
echo.

REM Check openpyxl
echo [2/4] Checking openpyxl...

python -c "import openpyxl" >nul 2>&1

if errorlevel 1 (
    echo ERROR: openpyxl is missing.
    goto INSTALL_REQUIRED
)

echo openpyxl OK.
echo.

REM Check Pillow
echo [3/4] Checking Pillow...

python -c "from PIL import Image, ImageTk" >nul 2>&1

if errorlevel 1 (
    echo ERROR: Pillow is missing.
    goto INSTALL_REQUIRED
)

echo Pillow OK.
echo.

REM Check Tkinter
echo [4/4] Checking Tkinter...

python -c "import tkinter" >nul 2>&1

if errorlevel 1 (
    echo ERROR: Tkinter is missing.
    goto ERROR_EXIT
)

echo Tkinter OK.
echo.

echo ============================================
echo   All prerequisites satisfied.
echo ============================================
echo.

echo Starting MISRA Rating Tool...
python misra_rating_tool_v3.py

if errorlevel 1 goto ERROR_EXIT

exit /b 0

:INSTALL_REQUIRED

echo.
echo One or more Python dependencies are missing.
echo.
echo Please install the required dependencies:
echo.
echo python -m pip install -r requirements.txt
echo.
echo If installation fails with HTTP 401,
echo verify your Bosch Artifactory credentials.
echo.
pause
exit /b 1

:ERROR_EXIT

echo.
echo Tool cannot start.
echo Please resolve the errors shown above.
echo.
pause
exit /b 1