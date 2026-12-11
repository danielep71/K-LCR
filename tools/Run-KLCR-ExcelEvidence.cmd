@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Run-KLCR-ExcelEvidence.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    exit /b 1
)

echo K-LCR Excel run, unattended
echo.
echo Repository:
echo   %CD%
echo.

powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%SCRIPT%" -AllowVbomAccess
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
exit /b %RC%
