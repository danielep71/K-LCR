@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Verify-KLCR-Branch.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    echo.
    pause
    exit /b 1
)

rem Checks out a branch of origin in a worktree of its own and runs its
rem repository checks and the Excel run, or only the checks when the second
rem argument is quick, then prints a summary to report. The branch is the
rem first argument; when the file is double-clicked, the branch and the mode
rem are asked for.
set "BRANCH=%~1"
set "MODE=%~2"
set "QUICK="
set "KNOWN="
if not defined BRANCH (
    set /p "BRANCH=Branch to verify, as on GitHub: "
    set /p "MODE=Quick run, repository checks only, without Excel (Y/N)? "
)
if not defined BRANCH (
    echo ERROR: no branch given.
    echo.
    pause
    exit /b 1
)
if not defined MODE set "MODE=full"
if /i "%MODE%"=="quick" set "QUICK=-Quick"
if /i "%MODE%"=="-quick" set "QUICK=-Quick"
if /i "%MODE%"=="/quick" set "QUICK=-Quick"
if /i "%MODE%"=="y" set "QUICK=-Quick"
if /i "%MODE%"=="yes" set "QUICK=-Quick"
if defined QUICK set "KNOWN=1"
if /i "%MODE%"=="full" set "KNOWN=1"
if /i "%MODE%"=="n" set "KNOWN=1"
if /i "%MODE%"=="no" set "KNOWN=1"
if not defined KNOWN (
    echo ERROR: the second argument must be quick, or left out for the full run: %MODE%
    echo.
    pause
    exit /b 1
)

echo K-LCR branch verification
echo.
echo Repository:
echo   %CD%
echo.

powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%SCRIPT%" -Branch "%BRANCH%" -RepoRoot "%REPO_ROOT%" %QUICK%
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo PASS: every step that ran passed.
) else if "%RC%"=="2" (
    echo NOT RUN: nothing failed, but a step did not run or was incomplete.
) else (
    echo FAILED: see the summary above, exit code %RC%.
)
echo.
pause
exit /b %RC%
