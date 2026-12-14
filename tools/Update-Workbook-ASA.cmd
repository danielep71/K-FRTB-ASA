@echo off
setlocal EnableExtensions
rem Updates this checkout to a branch of origin and builds a development
rem workbook from it: tools\Build-Workbook.ps1 -RunTests -Force. The branch is
rem the first argument; double-clicked, it asks for it, with main as the
rem default. It stops when tracked files have local changes, and copies an
rem existing dist\K-FRTB-ASA.xlsm to dist\K-FRTB-ASA-before-<timestamp>.xlsm
rem first, because -Force overwrites it. Close the workbook in Excel first.
if "%~1"=="--from-copy" goto :main

rem git switch can rewrite this file while cmd.exe is still reading it, so the
rem rest runs from a copy in the temporary folder. The copy is started without
rem CALL, which hands control to it for good: this file is not read again.
set "SELF_COPY=%TEMP%\Update-Workbook-ASA.cmd"
copy /y "%~f0" "%SELF_COPY%" >nul
if errorlevel 1 (
    echo ERROR: the launcher cannot be copied to the temporary folder.
    echo.
    pause
    exit /b 1
)
"%SELF_COPY%" --from-copy "%~dp0." %*
rem Reached only when the copy could not be started
exit /b 1

:main
set "REPO_ROOT=%~2\.."
set "BRANCH=%~3"
set "DEFAULT_BRANCH=main"
cd /d "%REPO_ROOT%" 2>nul
if errorlevel 1 (
    echo ERROR: repository folder not found:
    call :echovar REPO_ROOT
    goto :fail
)
set "REPO_ROOT=%CD%"
set "SCRIPT=%REPO_ROOT%\tools\Build-Workbook.ps1"
set "OUTPUT=%REPO_ROOT%\dist\K-FRTB-ASA.xlsm"

if not defined BRANCH set /p "BRANCH=Branch to build, as on GitHub [%DEFAULT_BRANCH%]: "
if not defined BRANCH set "BRANCH=%DEFAULT_BRANCH%"
set "BRANCH=%BRANCH:"=%"
if not defined BRANCH (
    echo ERROR: no branch given.
    goto :fail
)

where git >nul 2>&1
if errorlevel 1 (
    echo ERROR: git is not on the PATH.
    goto :fail
)

rem Local changes to tracked files would be carried to the other branch or
rem stop the pull, so nothing is changed while there are any
set "DIRTY="
for /f "delims=" %%L in ('git status --porcelain --untracked-files=no') do set "DIRTY=1"
if defined DIRTY (
    echo ERROR: tracked files have local changes; commit or discard them first:
    git status --short --untracked-files=no
    goto :fail
)

echo K-FRTB-ASA development workbook update
echo.
echo Branch:
call :echovar BRANCH
echo Repository:
call :echovar REPO_ROOT
echo.
git fetch origin
if errorlevel 1 goto :gitfail
git switch "%BRANCH%"
if errorlevel 1 goto :gitfail
git pull --ff-only origin "%BRANCH%"
if errorlevel 1 goto :gitfail
git log -1 --format="Commit: %%h %%s"
echo.

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    call :echovar SCRIPT
    goto :fail
)
if exist "%OUTPUT%" (
    call :backup
    if errorlevel 1 goto :fail
)

echo Building the development workbook, with the calculation and the regression test
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -RunTests -Force
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo SUCCESS: workbook updated:
    call :echovar OUTPUT
) else (
    echo FAILED: the build returned exit code %RC%.
)
echo.
pause
exit /b %RC%

:backup
rem Copies the existing workbook next to it, with the date and time in its name
set "STAMP="
for /f "delims=" %%T in ('powershell.exe -NoProfile -Command "Get-Date -Format yyyyMMdd-HHmmss"') do set "STAMP=%%T"
if not defined STAMP set "STAMP=%RANDOM%"
set "BACKUP=%REPO_ROOT%\dist\K-FRTB-ASA-before-%STAMP%.xlsm"
copy /y "%OUTPUT%" "%BACKUP%" >nul
if errorlevel 1 (
    echo ERROR: the existing workbook cannot be copied; is it open in Excel?
    exit /b 1
)
echo Copy of the previous workbook:
call :echovar BACKUP
echo.
exit /b 0

:gitfail
echo ERROR: the branch could not be updated; see the message above.
:fail
echo.
pause
exit /b 1

:echovar
rem Prints the value of the named variable, indented. Delayed expansion
rem inserts the value after the line is parsed, so ampersands, pipes,
rem redirections and parentheses in a path are printed, never run.
setlocal EnableDelayedExpansion
echo(  !%~1!
endlocal
exit /b 0
