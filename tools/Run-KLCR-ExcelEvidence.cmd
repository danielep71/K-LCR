@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Run-KLCR-ExcelEvidence.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    echo.
    pause
    exit /b 1
)

rem Records the Excel run of the commit checked out, unattended. Arguments
rem are passed to the script, for example -TimeoutSeconds 900 or
rem -Python "py -3.13"; -AllowVbomAccess is always passed, so do not repeat it.
echo K-LCR Excel run, unattended
echo.
echo Repository:
echo   %CD%
echo.

powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%SCRIPT%" -AllowVbomAccess %*
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo PASS: the evidence of the Excel run passed the check.
) else if "%RC%"=="2" (
    echo NOT RUN: the check found no output of a run, or could not run.
) else (
    echo FAILED: see the report, exit code %RC%.
)
if exist "%REPO_ROOT%\test-results\excel-run-report.txt" start "" notepad "%REPO_ROOT%\test-results\excel-run-report.txt"
echo.
pause
exit /b %RC%
