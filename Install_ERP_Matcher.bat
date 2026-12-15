@echo off
setlocal EnableExtensions DisableDelayedExpansion
title ERP Data Matcher V3 - Installation

cd /d "%~dp0" || goto failed

echo ==========================================
echo     ERP DATA MATCHER V3 - INSTALLATION
echo ==========================================
echo.

if not exist "app.py" goto failed
if not exist "requirements.txt" goto failed
if not exist "pages\excel_matching.py" goto failed
if not exist "pages\general_migration.py" goto failed
if not exist "pages\data_comparison.py" goto failed

REM Install the source already supplied in this directory.
REM No Git credentials, clone, checkout, or source update is performed.
REM Stop the application before modifying its Python environment.
powershell -NoProfile -NonInteractive -Command "try { if ([System.Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners() | Where-Object { $_.Port -eq 8501 }) { exit 1 }; exit 0 } catch { exit 2 }"
if errorlevel 1 goto app_running

REM Check existing virtual environment.
if exist ".venv\Scripts\python.exe" goto install_packages
if exist ".venv" goto incomplete_venv

echo Checking Python 3.14...

py -3.14 --version >nul 2>&1
if not errorlevel 1 goto create_with_launcher

python -c "import sys; sys.exit(sys.version_info[:2] != (3,14))" >nul 2>&1
if errorlevel 1 goto python_missing

echo Creating virtual environment...
python -m venv .venv
if errorlevel 1 goto failed
goto install_packages

:create_with_launcher
echo Creating virtual environment...
py -3.14 -m venv .venv
if errorlevel 1 goto failed

:install_packages
set "PYTHON=.venv\Scripts\python.exe"

if exist ".venv\erp_matcher.ready" del /q ".venv\erp_matcher.ready"
if exist ".venv\erp_matcher.ready" goto failed

"%PYTHON%" -c "import sys; sys.exit(sys.version_info[:2] != (3,14))"
if errorlevel 1 goto python_missing

echo.
echo Installing required Python packages...

"%PYTHON%" -m pip install -r requirements.txt
if errorlevel 1 goto failed

echo.
echo Verifying dependencies...

"%PYTHON%" -m pip check
if errorlevel 1 goto failed

"%PYTHON%" -c "import streamlit, pandas, openpyxl"
if errorlevel 1 goto failed

echo.
echo Verifying application syntax...

"%PYTHON%" -m py_compile app.py pages\excel_matching.py pages\general_migration.py pages\data_comparison.py
if errorlevel 1 goto failed

echo Installation successful > ".venv\erp_matcher.ready"
if errorlevel 1 goto marker_failed

echo.
echo ==========================================
echo       INSTALLATION SUCCESSFUL
echo ==========================================
echo.
echo Double-click Launch_ERP_Matcher.bat
echo to start the application.
echo.

if /i not "%~1"=="/nopause" pause
exit /b 0

:app_running
echo.
echo ERROR: Port 8501 is in use or could not be checked.
echo Stop the application before installing or repairing dependencies.
goto failed

:incomplete_venv
echo.
echo ERROR: An existing .venv directory has no Python executable.
echo Contact the IT team before repairing or replacing it.
goto failed

:python_missing
echo.
echo ERROR: Python 3.14 is required.
echo Tested development version: Python 3.14.10
echo Download Python from https://www.python.org/downloads/
echo If an incompatible virtual environment exists,
echo contact the development team before replacing it.
goto failed

:marker_failed
if exist ".venv\erp_matcher.ready" del /q ".venv\erp_matcher.ready"
if exist ".venv\erp_matcher.ready" echo WARNING: Could not remove readiness marker. Do not launch.
goto failed

:failed
echo.
echo ==========================================
echo          INSTALLATION FAILED
echo ==========================================
echo Review the error above or contact the IT team.

if /i not "%~1"=="/nopause" pause
exit /b 1
