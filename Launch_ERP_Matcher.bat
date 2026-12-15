@echo off
setlocal EnableExtensions DisableDelayedExpansion
title ERP Data Matcher V3

cd /d "%~dp0" || goto failed

echo ==========================================
echo          ERP DATA MATCHER V3
echo ==========================================
echo.

if not exist "app.py" goto source_missing
if not exist "pages\excel_matching.py" goto source_missing
if not exist "pages\general_migration.py" goto source_missing
if not exist "pages\data_comparison.py" goto source_missing

if not exist ".venv\Scripts\python.exe" goto install_required
if not exist ".venv\erp_matcher.ready" goto install_required

echo Verifying local Python environment...
".venv\Scripts\python.exe" -c "import sys; sys.exit(sys.version_info[:2] != (3,14))"
if errorlevel 1 goto install_required
".venv\Scripts\python.exe" -c "import streamlit, pandas, openpyxl"
if errorlevel 1 goto install_required

echo Checking local application port...

powershell -NoProfile -NonInteractive -Command "try { if ([System.Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners() | Where-Object { $_.Port -eq 8501 }) { exit 1 }; exit 0 } catch { exit 2 }"

if errorlevel 2 goto port_check_failed
if errorlevel 1 goto port_unavailable

echo.
echo Starting ERP Data Matcher V3...
echo.
echo Application URL:
echo http://127.0.0.1:8501
echo.
echo Processing is restricted to this computer.
echo Keep this window open while using the application.
echo Press Ctrl+C to stop the application.
echo.

".venv\Scripts\python.exe" -m streamlit run app.py ^
    --server.address=127.0.0.1 ^
    --server.port=8501 ^
    --server.headless=false ^
    --server.enableCORS=true ^
    --server.enableXsrfProtection=true ^
    --server.enableStaticServing=false ^
    --server.maxUploadSize=200 ^
    --browser.serverAddress=127.0.0.1 ^
    --browser.serverPort=8501 ^
    --browser.gatherUsageStats=false ^
    --client.showErrorDetails=none

if errorlevel 1 goto failed

exit /b 0

:source_missing
echo.
echo ERROR: Required V3 application files are missing.
echo Contact the IT team for a complete application copy.
goto failed

:install_required
echo.
echo Installation is required or the Python environment is incompatible.
echo Run Install_ERP_Matcher.bat first.
if /i not "%~1"=="/nopause" pause
exit /b 1

:port_unavailable
echo.
echo ERROR: Port 8501 is already in use.
echo If you know ERP Data Matcher V3 is running, use its existing window.
echo Otherwise contact the IT team. No second server will be started.
if /i not "%~1"=="/nopause" pause
exit /b 1

:port_check_failed
echo.
echo ERROR: Could not verify local port 8501.
echo Contact the IT team. The application will not start.
goto failed

:failed
echo.
echo Application startup failed.
echo Contact the development team.
if /i not "%~1"=="/nopause" pause
exit /b 1
