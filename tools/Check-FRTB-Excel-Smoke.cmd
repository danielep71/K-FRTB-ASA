@echo off
setlocal EnableExtensions
rem Runs the smoke Excel check of a branch with nobody at the keyboard: one
rem development build with the regression test, then the acceptance checks
rem except the three that take most of the time, about a minute. It asks
rem nothing and does not wait for a key, so a scheduled task, a hook or another
rem script can start it and read the exit code: 0 passed, 1 findings, 2 not
rem started. It is not evidence: record a full run before an integration.
rem   First argument: the branch of origin, default release/v0.3.0.
rem   Second argument: check names separated by commas to run only those, for
rem   example DATA_VALIDATION,KEY_HIGHLIGHTS, for a change to the area they read.
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"
set "SCRIPT=%~dp0Check-FRTB-Excel.ps1"
if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    exit /b 2
)
set "BRANCH=%~1"
if not defined BRANCH set "BRANCH=release/v0.3.0"
set "CHECKS=%~2"
set "SELECT=-Smoke"
if defined CHECKS set "SELECT=-Checks %CHECKS%"
echo K-FRTB-ASA smoke Excel check of %BRANCH%
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -Branch "%BRANCH%" %SELECT% -NoPrompt
set "RC=%ERRORLEVEL%"
if "%RC%"=="0" (
    echo PASS: the smoke checks passed.
) else if "%RC%"=="1" (
    echo FINDINGS: some checks failed; see the summary above.
) else (
    echo NOT STARTED: the check stopped with exit code %RC%; see the message above.
)
exit /b %RC%
