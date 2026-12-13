@echo off
setlocal
title ERP Target Matcher - Update

cd /d "%~dp0" || goto failed
echo ==========================================
echo        ERP TARGET MATCHER - UPDATE
echo ==========================================
echo.
echo Save any required Excel outputs and stop the app.

where git >nul 2>&1
if errorlevel 1 goto failed
if not exist ".git" goto failed
if not exist "Install_ERP_Matcher.bat" goto failed

powershell -NoProfile -NonInteractive -Command "try { if ([System.Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners() | Where-Object { $_.Port -eq 8501 }) { exit 1 }; exit 0 } catch { exit 2 }"
if errorlevel 1 goto app_running

set "BRANCH="
for /f "delims=" %%B in ('git branch --show-current') do set "BRANCH=%%B"
if not "%BRANCH%"=="main" goto wrong_branch

set "REMOTE="
for /f "delims=" %%R in ('git remote get-url origin') do set "REMOTE=%%R"
if /i not "%REMOTE%"=="https://github.com/saravanan0515/NEW-ERP-TARGET-MATCHER.git" goto wrong_remote

git diff --quiet --
if errorlevel 1 goto local_changes

git diff --cached --quiet --
if errorlevel 1 goto local_changes

echo Checking GitHub for the latest version...

git fetch origin refs/heads/main:refs/remotes/origin/main
if errorlevel 1 goto failed

git merge-base --is-ancestor HEAD origin/main
if errorlevel 1 goto local_changes

REM Keep the update and exit in one parsed block because
REM Git may update this batch file during the merge.

(
    echo Applying safe fast-forward update...

    if exist ".venv\erp_matcher.ready" del /q ".venv\erp_matcher.ready"

    if exist ".venv\erp_matcher.ready" (
        echo ERROR: Could not clear installation status.
        pause
        exit /b 1
    )

    git merge --ff-only --no-overwrite-ignore origin/main

    if errorlevel 1 (
        echo ERROR: Update could not be applied safely.
        echo Contact the development team.
        pause
        exit /b 1
    )

    call Install_ERP_Matcher.bat /nopause

    if errorlevel 1 (
        echo ERROR: Dependency installation failed.
        echo Run Install_ERP_Matcher.bat again after resolving the error.
        pause
        exit /b 1
    )

    echo.
    echo ==========================================
    echo          UPDATE SUCCESSFUL
    echo ==========================================

    git log -1 --oneline

    echo Double-click Launch_ERP_Matcher.bat to use the latest version.

    pause
    exit /b 0
)

:app_running
echo ERROR: Stop the application first or resolve the port check failure.
goto failed

:wrong_branch
echo ERROR: Updates must be applied on the main branch.
goto failed

:wrong_remote
echo ERROR: Unexpected GitHub remote URL.
goto failed

:local_changes
echo ERROR: Local changes or commits prevent a safe update.
echo Contact the development team. No force reset will be performed.
goto failed

:failed
echo.
echo Update failed. Review the error above.
pause
exit /b 1