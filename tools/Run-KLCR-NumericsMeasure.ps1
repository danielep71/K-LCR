<#
.SYNOPSIS
Measure in Excel how each candidate arithmetic sums 1,000,000 synthetic
amounts, for the numerical policy (#262).

.DESCRIPTION
Unattended, in a hidden Excel with a new, empty workbook:

1. Imports src\api\LCR_API_Reconcile.bas and tests\host\TEST_LCR_Numerics.bas
   from the checkout.
2. Calls TEST_LCR_Numerics_Report: each option sums the same records in
   their order and reversed, and is timed.
3. Writes test-results\numerics\numerics.log: the commit, the host and the
   lines of the report. It holds no path, machine or user name.

The workbook is never saved. The setting Trust access to the VBA project
object model is switched on for the run and restored at the end. The amounts
are synthetic: this measures arithmetic and validates no calculation.

.PARAMETER Records
The number of records. Default 1000000.

.PARAMETER TimeoutSeconds
The time limit of the measurement, after which Excel is stopped. Default 600.

.NOTES
Requirements: Windows desktop Excel 64-bit and Git.

Exit codes: 0 the log is complete; 1 a step failed.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Run-KLCR-NumericsMeasure.ps1

Measures the options and prints the log.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [ValidateRange(2, 1000000)]
    [int]$Records = 1000000,

    [Parameter(Mandatory = $false)]
    [ValidateRange(30, 7200)]
    [int]$TimeoutSeconds = 600
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$msoAutomationSecurityLow = 1
$xlDecimalSeparator = 3
$vbomPath = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"
$sources = @("src/api/LCR_API_Reconcile.bas", "tests/host/TEST_LCR_Numerics.bas")

$repo = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$outputFolder = Join-Path (Join-Path $repo "test-results") "numerics"
$logPath = Join-Path $outputFolder "numerics.log"

function Invoke-Git {
    # Git's output for the checkout, or a failure naming the command.
    param([Parameter(Mandatory = $true)][string[]]$Arguments)
    $previous = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $output = @(& git -C $repo @Arguments 2>$null)
        $code = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previous
    }
    if ($code -ne 0) { throw "git $($Arguments[0]) failed with exit code $code." }
    return $output
}

function Get-ExcelProcessId {
    # The process of one Excel instance, from its main window handle.
    param([Parameter(Mandatory = $true)]$Excel)
    if (-not ("KLcr.NativeWindow" -as [type])) {
        Add-Type -Namespace KLcr -Name NativeWindow -MemberDefinition @"
[DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
"@
    }
    [uint32]$processId = 0
    $null = [KLcr.NativeWindow]::GetWindowThreadProcessId([IntPtr]$Excel.Hwnd, [ref]$processId)
    return [int]$processId
}

$vbomSaved = $false
$vbomPrevious = $null
$excel = $null
$workbook = $null
$watchdog = $null
$exitCode = 1

try {
    if ($env:OS -ne "Windows_NT") { throw "This script needs Windows desktop Excel." }
    if (Test-Path -LiteralPath $logPath) { Remove-Item -LiteralPath $logPath -Force }

    # The modules measured must be those of the commit.
    $commit = [string](Invoke-Git -Arguments @("rev-parse", "HEAD") | Select-Object -First 1)
    $changes = @(Invoke-Git -Arguments (@("status", "--porcelain", "--") + $sources))
    if ($changes.Count -gt 0) { throw "The measured modules have local changes; run from a clean checkout." }

    # Access to the VBA project, restored in finally.
    $current = $null
    if (Test-Path -LiteralPath $vbomPath) {
        $current = Get-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -ErrorAction SilentlyContinue
    }
    else {
        $null = New-Item -Path $vbomPath -Force
    }
    if ($null -ne $current) { $vbomPrevious = $current.AccessVBOM }
    $vbomSaved = $true
    Set-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -Value 1 -Type DWord

    # A new workbook with the two modules, in an Excel of its own.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = $msoAutomationSecurityLow
    $workbook = $excel.Workbooks.Add()
    foreach ($source in $sources) {
        $null = $workbook.VBProject.VBComponents.Import((Join-Path $repo $source.Replace("/", "\")))
    }

    # The measurement, within the time limit: a separate process stops Excel
    # when it is exceeded, so that a dialog never holds the run.
    Write-Host "Measuring $Records records: this can take a few minutes."
    $command = "Start-Sleep -Seconds $TimeoutSeconds; Stop-Process -Id $(Get-ExcelProcessId -Excel $excel) -Force -ErrorAction SilentlyContinue"
    $watchdog = Start-Process -FilePath "powershell.exe" -WindowStyle Hidden -PassThru `
        -ArgumentList ('-NoProfile -NonInteractive -Command "' + $command + '"')
    $report = [string]$excel.Run("'$($workbook.Name)'!TEST_LCR_Numerics.TEST_LCR_Numerics_Report", $Records)

    $lines = @(
        "COMMIT=$commit",
        "HOST=$($excel.Name); version=$($excel.Version); build=$($excel.Build); os=$($excel.OperatingSystem); decimal=$($excel.International($xlDecimalSeparator))"
    ) + @($report -split "`n")
    $null = New-Item -ItemType Directory -Force -Path $outputFolder
    [System.IO.File]::WriteAllText($logPath, ($lines -join "`n") + "`n", (New-Object System.Text.UTF8Encoding($false)))
    Write-Host ""
    $lines | ForEach-Object { Write-Host $_ }
    Write-Host ""
    if ($lines[-1] -ne "END=complete") { throw "The report is not complete." }
    $exitCode = 0
    Write-Host "Log: test-results\numerics\numerics.log"
}
catch {
    if ($null -ne $watchdog -and $watchdog.HasExited) {
        Write-Host "FAILED: the measurement did not finish within $TimeoutSeconds s; Excel was stopped."
    }
    else {
        Write-Host "FAILED: $($_.Exception.Message)"
    }
}
finally {
    if ($null -ne $watchdog -and -not $watchdog.HasExited) {
        Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue
    }
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch { Write-Host "WARNING: the workbook did not close: $($_.Exception.Message)" }
        $workbook = $null
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { Write-Host "WARNING: Excel did not quit: $($_.Exception.Message)" }
        $excel = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    if ($vbomSaved) {
        if ($null -ne $vbomPrevious) {
            Set-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -Value $vbomPrevious -Type DWord
        }
        else {
            Remove-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -ErrorAction SilentlyContinue
        }
    }
}
exit $exitCode
