<#
.SYNOPSIS
Record an Excel run of the neutral harness, unattended: build, synchronize,
compile, run, record the host and check the evidence against the commit.

.DESCRIPTION
Runs the recording of INSTALLATION.md (Recording host evidence) as one
command that asks nothing:

1. Checks that the working tree has no local changes to tracked files and
   reads the commit checked out (HEAD).
2. Builds the development workbook from the template with
   tools\Sync-KLCR-VBA.ps1 (-FromTemplate -Mode Development -IncludeSheets),
   then synchronizes the same workbook a second time. The second run
   prepares the evidence folder: the modules exported back from the
   workbook and candidate.txt.
3. Opens the workbook in its own Excel instance through automation, with
   macros enabled for that instance only, and compiles the VBA project with
   the VBE's Debug > Compile command.
4. Runs TEST_LCR_Excel_Evidence.SaveHarnessEvidence on the evidence folder.
   Then writes the large run folder test-results\excel-run-large with
   tools\check_excel_run.py --write-large (a flows.csv of 1,000,000
   records) and runs TEST_LCR_Excel_Evidence.SaveInputEvidence on the
   evidence folder, tests\contract and that folder: the unit suites of the
   API, every contract folder and the timed large run. It reads the peak
   working set of the Excel process afterwards, and removes the large run
   folder at the end.
5. Writes host.txt from what it observed: the Windows build read from the
   registry, the references of the VBA project, the compile result and the
   peak working set of Excel.
6. Closes the workbook without saving, quits Excel, and runs
   tools\check_excel_run.py on the folder. The report is saved as
   test-results\excel-run-report.txt.

Every Excel step has a time limit (-TimeoutSeconds). A dialog that would
block the run, such as a compile error, ends that step when the limit is
reached: Excel is stopped and the step is recorded as failed, so the run
never waits for a person. The workbook is never saved by this script after
the synchronizations.

.PARAMETER AllowVbomAccess
Turns on "Trust access to the VBA project object model" for the current
user in the registry for the duration of the run, and restores the previous
value afterwards, also when the run fails. Without it the setting must
already be on. A policy value, if one is set, wins over both.

.PARAMETER TimeoutSeconds
The time limit of each Excel step (synchronization, compile, harness run).
Default 600.

.PARAMETER InputTimeoutSeconds
The time limit of the input step (SaveInputEvidence), which validates the
large run. Default 7200.

.PARAMETER Python
The Python 3.12 (or later) launcher that runs check_excel_run.py. Default:
"py -3" when the Python launcher exists, otherwise "python".

.NOTES
Requirements: Windows desktop Excel 64-bit, Git and Python 3.12 or later on
the PATH, a clean checkout of the candidate commit. It writes only under
test-results\, which Git ignores, and, with -AllowVbomAccess, the one
registry value above. It recorded the run of 2026-12-11 (#15).

Exit codes: 0 the evidence passed the check; 1 the check failed, or a step
failed before it; 2 the check could not run or found no output of a run.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Run-KLCR-ExcelEvidence.ps1 -AllowVbomAccess

Records the run for the commit checked out and prints the check's report.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [switch]$AllowVbomAccess,

    [Parameter(Mandatory = $false)]
    [ValidateRange(30, 7200)]
    [int]$TimeoutSeconds = 600,

    [Parameter(Mandatory = $false)]
    [ValidateRange(60, 28800)]
    [int]$InputTimeoutSeconds = 7200,

    [Parameter(Mandatory = $false)]
    [string]$Python
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$msoAutomationSecurityLow = 1
$msoControlButton = 1
$compileControlId = 578
$vbomPath = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"
$vbomPolicyPath = "HKCU:\Software\Policies\Microsoft\Office\16.0\Excel\Security"

$scriptPath = $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($scriptPath)) {
    throw "Cannot determine the script path."
}
$repoRoot = Split-Path -Parent (Split-Path -Parent $scriptPath)
$results = Join-Path $repoRoot "test-results"
$workbookPath = Join-Path $results "K-LCR_Development.xlsm"
$evidencePath = Join-Path $results "excel-run"
$reportPath = Join-Path $results "excel-run-report.txt"
$largePath = Join-Path $results "excel-run-large"
$contractPath = Join-Path $repoRoot "tests\contract"
$syncScript = Join-Path $repoRoot "tools\Sync-KLCR-VBA.ps1"
$checker = Join-Path $repoRoot "tools\check_excel_run.py"

$steps = New-Object System.Collections.Generic.List[string]

function Write-Step {
    # One line of the run's own record, printed and kept for the report.
    param([Parameter(Mandatory = $true)][string]$Text)
    $steps.Add($Text)
    Write-Host $Text
}

function Invoke-Git {
    # Git's output, or a failure naming the command.
    param([Parameter(Mandatory = $true)][string[]]$Arguments)
    $previous = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $output = @(& git -C $repoRoot @Arguments 2>$null)
        $code = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previous
    }
    if ($code -ne 0) {
        throw "git $($Arguments -join ' ') failed with exit code $code."
    }
    return $output
}

function Get-WindowsName {
    # The Windows build as winver shows it, e.g.
    # Windows 11 Pro, version 24H2, OS build 26100.4061. The registry's
    # ProductName still says Windows 10 on Windows 11 (builds from 22000).
    $key = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion"
    $product = [string]$key.ProductName
    $build = [string]$key.CurrentBuild
    if ($build -match '^\d+$' -and [int]$build -ge 22000) {
        $product = $product -replace '^Windows 10', 'Windows 11'
    }
    return "$product, version $($key.DisplayVersion), OS build $build.$($key.UBR)"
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

function ConvertTo-ArgumentLine {
    # Start-Process joins its arguments with spaces without quoting them
    # (Windows PowerShell 5.1), so each argument is quoted here.
    param([Parameter(Mandatory = $true)][string[]]$Arguments)
    return (@(foreach ($argument in $Arguments) { '"' + ($argument -replace '"', '\"') + '"' }) -join " ")
}

function Start-Watchdog {
    # A separate process that stops Excel when a step outlives its limit, so
    # that a modal dialog never holds the run.
    param(
        [Parameter(Mandatory = $true)][int]$ProcessId,
        [Parameter(Mandatory = $true)][int]$Seconds
    )
    $command = "Start-Sleep -Seconds $Seconds; Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue"
    $line = ConvertTo-ArgumentLine -Arguments @("-NoProfile", "-NonInteractive", "-Command", $command)
    return Start-Process -FilePath "powershell.exe" -WindowStyle Hidden -PassThru -ArgumentList $line
}

function Stop-Watchdog {
    # True when the watchdog had already fired, that is when Excel was stopped.
    param([Parameter(Mandatory = $true)]$Watchdog)
    $fired = $Watchdog.HasExited
    if (-not $fired) {
        Stop-Process -Id $Watchdog.Id -Force -ErrorAction SilentlyContinue
    }
    return $fired
}

function Invoke-Sync {
    # One run of the synchronization script in its own PowerShell process,
    # within the time limit.
    param([Parameter(Mandatory = $true)][string[]]$Arguments)
    # The synchronization writes the process ID of each Excel instance it
    # starts to this file, so that a timeout stops those instances and no
    # Excel the user opened meanwhile.
    $idFile = Join-Path $results "excel-run-sync-processes.txt"
    if (Test-Path -LiteralPath $idFile -PathType Leaf) {
        Remove-Item -LiteralPath $idFile -Force
    }
    $all = @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", $syncScript,
        "-WorkbookPath", $workbookPath, "-RepoRoot", $repoRoot, "-Mode", "Development",
        "-IncludeSheets", "-EvidenceDir", $evidencePath, "-ExcelProcessIdFile", $idFile) + $Arguments
    $line = ConvertTo-ArgumentLine -Arguments $all
    $process = Start-Process -FilePath "powershell.exe" -ArgumentList $line -NoNewWindow -PassThru
    # Windows PowerShell 5.1 leaves ExitCode empty unless the handle is read
    # before the wait; the wait without a limit then completes it.
    $null = $process.Handle
    if (-not $process.WaitForExit($TimeoutSeconds * 1000)) {
        # Stopping the synchronization's PowerShell process skips the cleanup
        # that would close its Excel instances, so they are stopped here.
        Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $idFile -PathType Leaf) {
            foreach ($text in @(Get-Content -LiteralPath $idFile)) {
                $id = 0
                if ([int]::TryParse($text.Trim(), [ref]$id) -and $id -gt 0) {
                    Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
                }
            }
        }
        throw "The synchronization did not finish within $TimeoutSeconds s; the Excel instances it started were stopped."
    }
    $process.WaitForExit()
    $code = $process.ExitCode
    if ($null -eq $code) {
        throw "The synchronization ended, but its exit code could not be read."
    }
    if ($code -ne 0) {
        throw "The synchronization failed with exit code $code."
    }
}

function Resolve-Python {
    # The command and arguments that start Python 3.
    if (-not [string]::IsNullOrWhiteSpace($Python)) {
        # An existing file is one executable, even with spaces in its path,
        # taken as a full path so that a change of folder keeps it;
        # anything else is a command and its arguments, such as "py -3".
        if (Test-Path -LiteralPath $Python -PathType Leaf) {
            return , @((Resolve-Path -LiteralPath $Python).ProviderPath)
        }
        $parts = @($Python -split '\s+' | Where-Object { $_ })
        return , $parts
    }
    if ($null -ne (Get-Command py -ErrorAction SilentlyContinue)) {
        return , @("py", "-3")
    }
    return , @("python")
}

$vbomSaved = $false
$vbomExisted = $false
$vbomPrevious = $null
$excel = $null
$workbook = $null
$compile = "NOT_RUN: the compile step was not reached"
$references = @()
$memory = ""
$exitCode = 1

try {
    if ($env:OS -ne "Windows_NT") {
        throw "This script needs Windows desktop Excel."
    }

    # 1. The candidate: a clean working tree, read from Git.
    $commit = [string](Invoke-Git -Arguments @("rev-parse", "HEAD") | Select-Object -First 1)
    $changes = @(Invoke-Git -Arguments @("status", "--porcelain", "--untracked-files=no"))
    if ($changes.Count -gt 0) {
        throw "The working tree has $($changes.Count) changed tracked file(s); record the run from a clean checkout."
    }
    Write-Step "Candidate: $commit (working tree clean)"

    # The VBA project object model must be reachable for the synchronization
    # and for the compile. The previous value is restored in finally.
    if ($AllowVbomAccess) {
        if (Test-Path -LiteralPath $vbomPolicyPath) {
            $policy = Get-ItemProperty -LiteralPath $vbomPolicyPath -Name AccessVBOM -ErrorAction SilentlyContinue
            if ($null -ne $policy) {
                Write-Warning "A policy sets AccessVBOM=$($policy.AccessVBOM); it wins over this run's setting."
            }
        }
        if (-not (Test-Path -LiteralPath $vbomPath)) {
            $null = New-Item -Path $vbomPath -Force
        }
        $current = Get-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -ErrorAction SilentlyContinue
        $vbomExisted = ($null -ne $current)
        if ($vbomExisted) {
            $vbomPrevious = $current.AccessVBOM
        }
        $vbomSaved = $true
        Set-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -Value 1 -Type DWord
        Write-Step "Trust access to the VBA project object model: on for this run"
    }

    # 2. Build from the template, then synchronize the same workbook again:
    # the second run is the round trip, and prepares the evidence folder.
    $null = New-Item -ItemType Directory -Force -Path $results
    Invoke-Sync -Arguments @("-FromTemplate")
    Write-Step "Synchronization 1 (from the template): exit code 0"
    Invoke-Sync -Arguments @("-NoBackup")
    Write-Step "Synchronization 2 (the same workbook again): exit code 0"
    if (-not (Test-Path -LiteralPath (Join-Path $evidencePath "candidate.txt") -PathType Leaf)) {
        throw "No candidate.txt in $evidencePath after the synchronization (is Git on the PATH?)."
    }

    # 3. Open the workbook in its own instance, macros enabled for it only.
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = $msoAutomationSecurityLow
    $excelId = Get-ExcelProcessId -Excel $excel
    $workbook = $excel.Workbooks.Open($workbookPath)
    $references = @(foreach ($reference in $workbook.VBProject.References) { [string]$reference.Description })

    $vbe = $excel.VBE
    $vbe.MainWindow.Visible = $true
    $control = $vbe.CommandBars.FindControl($msoControlButton, $compileControlId)
    if ($null -eq $control) {
        $compile = "NOT_RUN: the VBE's Compile command was not found"
    }
    elseif (-not $control.Enabled) {
        $compile = "NOT_RUN: the VBE's Compile command was disabled before compiling"
    }
    else {
        $watchdog = Start-Watchdog -ProcessId $excelId -Seconds $TimeoutSeconds
        try {
            $control.Execute()
        }
        catch {
            # Reported below: the watchdog stopped Excel, or the call failed.
        }
        if (Stop-Watchdog -Watchdog $watchdog) {
            $compile = "FAIL: the compile did not finish within $TimeoutSeconds s; a compile error dialog is likely, compile by hand to read it"
            Write-Step "Compile: $compile"
            throw "The VBA project did not compile; the harness was not run."
        }
        if ($control.Enabled) {
            $compile = "FAIL: the VBE's Compile command is still enabled after compiling"
        }
        else {
            $compile = "PASS"
        }
    }
    Write-Step "Compile: $compile"
    $vbe.MainWindow.Visible = $false
    if ($compile -ne "PASS") {
        throw "The VBA project did not compile; the harness was not run."
    }

    # 4. Run the harness and save its evidence.
    $watchdog = Start-Watchdog -ProcessId $excelId -Seconds $TimeoutSeconds
    $runError = $null
    try {
        $null = $excel.Run("'$($workbook.Name)'!TEST_LCR_Excel_Evidence.SaveHarnessEvidence", $evidencePath)
    }
    catch {
        $runError = $_.Exception.Message
    }
    if (Stop-Watchdog -Watchdog $watchdog) {
        throw "The harness run did not finish within $TimeoutSeconds s."
    }
    if ($null -ne $runError) {
        throw "The harness run failed: $runError"
    }
    Write-Step "Harness run: SaveHarnessEvidence completed"

    # The large run folder, written by the checker so that it can write the
    # same folder again when it checks the evidence.
    if (Test-Path -LiteralPath $largePath) {
        Remove-Item -LiteralPath $largePath -Recurse -Force
    }
    $pythonCommand = Resolve-Python
    $arguments = @($pythonCommand | Select-Object -Skip 1) + @($checker, "--write-large", $largePath, "--root", $repoRoot)
    $previous = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $null = & $pythonCommand[0] @arguments 2>&1
        $writeCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previous
    }
    if ($writeCode -ne 0) {
        throw "The large run folder could not be written (exit code $writeCode)."
    }
    Write-Step "Large run folder: written by check_excel_run.py --write-large"

    # Run the input evidence: the unit suites, the contract folders and the
    # large run, under its own time limit.
    $watchdog = Start-Watchdog -ProcessId $excelId -Seconds $InputTimeoutSeconds
    $runError = $null
    try {
        $null = $excel.Run("'$($workbook.Name)'!TEST_LCR_Excel_Evidence.SaveInputEvidence", $evidencePath,
            $contractPath, $largePath)
    }
    catch {
        $runError = $_.Exception.Message
    }
    if (Stop-Watchdog -Watchdog $watchdog) {
        throw "The input run did not finish within $InputTimeoutSeconds s."
    }
    if ($null -ne $runError) {
        throw "The input run failed: $runError"
    }
    $peak = (Get-Process -Id $excelId -ErrorAction SilentlyContinue).PeakWorkingSet64
    if ($null -ne $peak) {
        $memory = "$([math]::Round($peak / 1MB)) MiB peak working set of the Excel process"
    }
    Write-Step "Input run: SaveInputEvidence completed ($memory)"
}
catch {
    Write-Step "FAILED: $($_.Exception.Message)"
}
finally {
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) } catch {}
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $largePath) {
        Remove-Item -LiteralPath $largePath -Recurse -Force -ErrorAction SilentlyContinue
    }

    if ($vbomSaved) {
        if ($vbomExisted) {
            Set-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -Value $vbomPrevious -Type DWord
        }
        else {
            Remove-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -ErrorAction SilentlyContinue
        }
        Write-Step "Trust access to the VBA project object model: restored"
    }
}

# 5. host.txt, from what this run observed; written only when the harness
# ran, so that a failed run leaves no host record behind.
if (Test-Path -LiteralPath (Join-Path $evidencePath "environment.txt") -PathType Leaf) {
    $hostLines = @(
        "windows=$(Get-WindowsName)",
        "references=$($references -join '; ')",
        "compile=$compile"
    )
    if ($memory) {
        $hostLines += "memory=$memory"
    }
    [System.IO.File]::WriteAllText((Join-Path $evidencePath "host.txt"), ($hostLines -join "`n") + "`n",
        (New-Object System.Text.ASCIIEncoding))
    Write-Step "host.txt: written from the registry, the project's references and the compile result"
}

# 6. The check, whose verdict is the run's.
$pythonCommand = Resolve-Python
$previous = $ErrorActionPreference
$ErrorActionPreference = "Continue"
try {
    $arguments = @($pythonCommand | Select-Object -Skip 1) + @($checker, $evidencePath, "--commit", "HEAD", "--root", $repoRoot)
    $checkOutput = @(& $pythonCommand[0] @arguments 2>&1 | ForEach-Object { [string]$_ })
    $checkCode = $LASTEXITCODE
}
catch {
    $checkOutput = @("excel-run: NOT_RUN (Python could not be started: $($_.Exception.Message))")
    $checkCode = 2
}
finally {
    $ErrorActionPreference = $previous
}
foreach ($line in $checkOutput) {
    Write-Host $line
}

$failedStep = @($steps | Where-Object { $_ -like "FAILED:*" }).Count -gt 0
if ($failedStep) {
    $exitCode = 1
}
else {
    $exitCode = $checkCode
}
$report = @("K-LCR Excel run, recorded by tools\Run-KLCR-ExcelEvidence.ps1", "") + @($steps) + @("") + $checkOutput
[System.IO.File]::WriteAllText($reportPath, ($report -join "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding($false)))
Write-Host ""
Write-Host "Report: $reportPath (exit code $exitCode)"
exit $exitCode
