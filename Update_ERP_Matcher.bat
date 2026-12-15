@echo off
setlocal EnableExtensions DisableDelayedExpansion
title ERP Data Matcher V3 - Update
cd /d "%~dp0" || goto failed
set "EXPECTED_REMOTE=https://github.com/nvailabs/ERP-Data-Matcher-V3.git"
set "EXPECTED_BRANCH=feature/data-comparison"
echo ==========================================
echo       ERP DATA MATCHER V3 - UPDATE
echo ==========================================
echo Save required Excel outputs and stop the app.
where git >nul 2>&1
if errorlevel 1 goto failed
if not exist ".git" goto failed
if not exist "Install_ERP_Matcher.bat" goto failed
powershell -NoProfile -NonInteractive -Command "try { if ([System.Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners() | Where-Object { $_.Port -eq 8501 }) { exit 1 }; exit 0 } catch { exit 2 }"
if errorlevel 1 goto app_running
set "BRANCH="
for /f "delims=" %%B in ('git branch --show-current') do set "BRANCH=%%B"
if not "%BRANCH%"=="%EXPECTED_BRANCH%" goto wrong_branch
set "REMOTE="
for /f "delims=" %%R in ('git remote get-url origin') do set "REMOTE=%%R"
if /i not "%REMOTE%"=="%EXPECTED_REMOTE%" goto wrong_remote
REM Check tracked and untracked non-ignored files. Fail closed on Git errors.
git status --porcelain --untracked-files=all >nul
if errorlevel 1 goto failed
for /f "delims=" %%S in ('git status --porcelain -uall') do goto local_changes
echo Checking GitHub for the latest version...
git fetch --no-tags origin "refs/heads/%EXPECTED_BRANCH%:refs/remotes/origin/%EXPECTED_BRANCH%"
if errorlevel 1 goto failed
git merge-base --is-ancestor HEAD "refs/remotes/origin/%EXPECTED_BRANCH%"
if errorlevel 1 goto local_changes
REM Recheck the working tree after network access.
git status --porcelain --untracked-files=all >nul
if errorlevel 1 goto failed
for /f "delims=" %%S in ('git status --porcelain -uall') do goto local_changes
REM Keep merge and remaining commands in a single parsed block because
REM the update may replace this running batch file.
(
    echo Applying safe fast-forward update...
    if exist ".venv\erp_matcher.ready" del /q ".venv\erp_matcher.ready"
    if exist ".venv\erp_matcher.ready" (
        echo ERROR: Could not clear installation status.
        if /i not "%~1"=="/nopause" pause
        exit /b 1
    )
    git merge --ff-only --no-overwrite-ignore "refs/remotes/origin/%EXPECTED_BRANCH%"
    if errorlevel 1 (
        echo ERROR: Update could not be applied safely.
        echo Contact IT. Run the installer before launching again.
        if /i not "%~1"=="/nopause" pause
        exit /b 1
    )
    call Install_ERP_Matcher.bat /nopause
    if errorlevel 1 (
        echo ERROR: Dependency installation failed.
        echo Run Install_ERP_Matcher.bat again after resolving the error.
        if /i not "%~1"=="/nopause" pause
        exit /b 1
    )
    if not exist ".venv\erp_matcher.ready" (
        echo ERROR: Installation readiness marker missing.
        if /i not "%~1"=="/nopause" pause
        exit /b 1
    )
    echo ==========================================
    echo          UPDATE SUCCESSFUL
    echo ==========================================
    git log -1 --oneline
    echo Double-click Launch_ERP_Matcher.bat to start.
    if /i not "%~1"=="/nopause" pause
    exit /b 0
)
:app_running
echo ERROR: Stop the application first or resolve the port check failure.
goto failed
:wrong_branch
echo ERROR: Updates must be applied on %EXPECTED_BRANCH%.
goto failed
:wrong_remote
echo ERROR: Unexpected GitHub remote URL.
goto failed
:local_changes
echo ERROR: Local changes, untracked files or local commits prevent a safe update.
echo Contact IT. No force reset will be performed.
goto failed
:failed
echo Update failed. Review the error above.
if /i not "%~1"=="/nopause" pause
exit /b 1
