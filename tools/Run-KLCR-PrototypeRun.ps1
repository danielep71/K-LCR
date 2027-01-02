<#
.SYNOPSIS
Run the prototype's own calculation in Excel at the last commit that holds it
and record what it writes, without changing its code (#255).

.DESCRIPTION
Since #259 Run LCR validates and stops, so this script works on an earlier
commit, by default 8e6af0c, the last one on which the prototype calculates:

1. Adds a detached worktree of that commit next to the checkout, in
   K-LCR-prototype-<first 12 characters of the commit>.
2. Builds the development workbook there from the template, with that
   commit's own tools\Sync-KLCR-VBA.ps1, and compiles it.
3. Unattended, in a hidden Excel: the engine self-test, Run LCR on the
   demonstration data, the self-test again, Validate inputs; then the cases
   N1 to N6, each on a fresh copy. It calls the forms of the commands that
   show no message box.
4. In a visible Excel, for four buttons: reads from the sheet where the button
   is, whether it is visible and the macro assigned to it, runs that macro as
   the button would, records the text of its message box and closes it. It
   makes no mouse click. Leave that Excel alone for the few seconds it shows.
5. Writes test-results\prototype-run\prototype-run.log in the checkout: each
   outcome, the Excel state before and after each step, and every non-empty
   cell of Results, LineCalc and Checks at full precision. It holds no path,
   machine or user name.
6. Removes the worktree and runs tools\check_prototype_run.py, which compares
   the figures with compute() of tools/lcr_spec.py at the same commit. That
   is consistency with the prototype's own model, not validation.

The workbook is never saved after the build. The setting Trust access to the
VBA project object model is switched on for the run and restored at the end.

.PARAMETER Commit
The commit to run. Default: 8e6af0c51a86c63d412c4194008d94c4ab5d09b7.

.PARAMETER Python
The Python that runs the check. Default: the checkout's
.venv\Scripts\python.exe when it exists, otherwise "python".

.PARAMETER TimeoutSeconds
The time limit of each step, after which Excel is stopped.
Default 300.

.NOTES
Requirements: Windows desktop Excel 64-bit, Git and Python 3.13. A worktree
of the same commit left by an earlier run must be removed first.

Exit codes: 0 the check passed; 1 a step or the check failed; 2 the check
could not run.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Run-KLCR-PrototypeRun.ps1

Records the run and prints the check's report.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$Commit = "8e6af0c51a86c63d412c4194008d94c4ab5d09b7",

    [Parameter(Mandatory = $false)]
    [string]$Python,

    [Parameter(Mandatory = $false)]
    [ValidateRange(30, 7200)]
    [int]$TimeoutSeconds = 300
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$msoAutomationSecurityLow = 1
$msoControlButton = 1
$compileControlId = 578
$xlCountrySetting = 2
$xlDecimalSeparator = 3
$vbomPath = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"

$repo = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$outputFolder = Join-Path (Join-Path $repo "test-results") "prototype-run"
$logPath = Join-Path $outputFolder "prototype-run.log"
$invariant = [System.Globalization.CultureInfo]::InvariantCulture
$log = New-Object System.Collections.Generic.List[string]

function Add-Record {
    # One log line: fields separated by tabs, with \, tab and line breaks
    # inside a field escaped.
    param([Parameter(Mandatory = $true)][AllowEmptyString()][AllowNull()][object[]]$Fields)
    $escaped = foreach ($field in $Fields) {
        ([string]$field).Replace("\", "\\").Replace("`t", "\t").Replace("`r`n", "\n").Replace("`n", "\n").Replace("`r", "\n")
    }
    $script:log.Add(($escaped -join "`t"))
}

function Invoke-Git {
    # Git's output for a folder, or a failure naming the command.
    param(
        [Parameter(Mandatory = $true)][string]$Folder,
        [Parameter(Mandatory = $true)][string[]]$Arguments
    )
    $previous = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $output = @(& git -C $Folder @Arguments 2>$null)
        $code = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previous
    }
    if ($code -ne 0) {
        throw "git $($Arguments[0]) failed with exit code $code."
    }
    return $output
}

function Get-WindowsName {
    # The Windows build as winver shows it.
    $key = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion"
    $product = [string]$key.ProductName
    $build = [string]$key.CurrentBuild
    if ($build -match '^\d+$' -and [int]$build -ge 22000) {
        $product = $product -replace '^Windows 10', 'Windows 11'
    }
    return "$product, version $($key.DisplayVersion), OS build $build.$($key.UBR)"
}

function Initialize-Native {
    # Reads and closes the message boxes of the Excel process (window class
    # #32770) on a thread of its own: Excel answers no call while one is open.
    if ("KLcr.Dialogs" -as [type]) { return }
    Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
namespace KLcr {
    public static class Dialogs {
        private delegate bool EnumProc(IntPtr window, IntPtr data);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc callback, IntPtr data);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumProc callback, IntPtr data);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder text, int size);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessageTimeout(IntPtr window, uint message, IntPtr size, StringBuilder text,
            uint flags, uint milliseconds, out IntPtr result);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr window, uint message, IntPtr first, IntPtr second);
        private static readonly List<string[]> messages = new List<string[]>();
        private static volatile bool answering;
        private static Thread thread;
        private static string ClassOf(IntPtr window) {
            StringBuilder text = new StringBuilder(256);
            GetClassName(window, text, text.Capacity);
            return text.ToString();
        }
        private static string TextOf(IntPtr window) {
            StringBuilder text = new StringBuilder(4096);
            IntPtr result;
            SendMessageTimeout(window, 0x000D, new IntPtr(text.Capacity), text, 2, 2000, out result);
            return text.ToString();
        }
        public static int ProcessOf(IntPtr window) {
            uint id;
            GetWindowThreadProcessId(window, out id);
            return (int)id;
        }
        private static IntPtr Find(int processId, out string title, out string text) {
            IntPtr found = IntPtr.Zero;
            List<string> parts = new List<string>();
            EnumWindows(delegate(IntPtr window, IntPtr data) {
                if (!IsWindowVisible(window) || ProcessOf(window) != processId || ClassOf(window) != "#32770") { return true; }
                found = window;
                EnumChildWindows(window, delegate(IntPtr child, IntPtr more) {
                    if (ClassOf(child) == "Static") {
                        string part = TextOf(child);
                        if (part.Length > 0) { parts.Add(part); }
                    }
                    return true;
                }, IntPtr.Zero);
                return false;
            }, IntPtr.Zero);
            title = found == IntPtr.Zero ? "" : TextOf(found);
            text = string.Join("\n", parts.ToArray());
            return found;
        }
        // Records each message box once, after two equal readings, and closes it.
        private static void Answer(int processId) {
            IntPtr last = IntPtr.Zero;
            IntPtr recorded = IntPtr.Zero;
            string lastText = "";
            while (answering) {
                string title;
                string text;
                IntPtr window = Find(processId, out title, out text);
                if (window != IntPtr.Zero && window == last && text == lastText) {
                    if (window != recorded) {
                        lock (messages) { messages.Add(new string[] { title, text }); }
                        recorded = window;
                    }
                    PostMessage(window, 0x0010, IntPtr.Zero, IntPtr.Zero);
                }
                if (window == IntPtr.Zero) { recorded = IntPtr.Zero; }
                last = window;
                lastText = text;
                Thread.Sleep(200);
            }
        }
        public static void Start(int processId) {
            lock (messages) { messages.Clear(); }
            answering = true;
            thread = new Thread(delegate() { Answer(processId); });
            thread.IsBackground = true;
            thread.Start();
        }
        // The title and the text of every message box since Start.
        public static string[][] Stop() {
            answering = false;
            thread.Join();
            lock (messages) { return messages.ToArray(); }
        }
    }
}
"@
}

function Start-Watchdog {
    # A separate process that stops Excel when a step outlives its limit, so
    # that an unexpected message box never holds the run.
    param([Parameter(Mandatory = $true)][int]$ProcessId)
    $command = "Start-Sleep -Seconds $TimeoutSeconds; Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue"
    $line = '-NoProfile -NonInteractive -Command "' + $command + '"'
    return Start-Process -FilePath "powershell.exe" -WindowStyle Hidden -PassThru -ArgumentList $line
}

function Stop-Watchdog {
    # Throws when the watchdog had fired, that is when Excel was stopped.
    param([Parameter(Mandatory = $true)]$Watchdog)
    if ($Watchdog.HasExited) {
        throw "A step did not finish within $TimeoutSeconds s; Excel was stopped."
    }
    Stop-Process -Id $Watchdog.Id -Force -ErrorAction SilentlyContinue
}

function Open-Excel {
    # A new Excel instance with macros enabled for it only.
    $script:excel = New-Object -ComObject Excel.Application
    $script:excel.Visible = $false
    $script:excel.DisplayAlerts = $false
    $script:excel.AutomationSecurity = $msoAutomationSecurityLow
    $script:excelId = [KLcr.Dialogs]::ProcessOf([IntPtr]$script:excel.Hwnd)
}

function Open-Workbook {
    # A fresh copy: the built workbook, read-only, never saved.
    $script:workbook = $script:excel.Workbooks.Open($script:workbookPath, 0, $true)
}

function Close-Workbook {
    if ($null -ne $script:workbook) {
        $open = $script:workbook
        $script:workbook = $null
        $open.Close($false)
    }
}

function Close-Excel {
    try { Close-Workbook } catch { Write-Host "WARNING: the workbook did not close: $($_.Exception.Message)" }
    if ($null -ne $script:excel) {
        try { $script:excel.Quit() } catch { Write-Host "WARNING: Excel did not quit: $($_.Exception.Message)" }
        $script:excel = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

function Get-State {
    # Calculation, ScreenUpdating and EnableEvents, as one text.
    return "$([int]$script:excel.Calculation)/$([bool]$script:excel.ScreenUpdating)/$([bool]$script:excel.EnableEvents)"
}

function Invoke-Step {
    # One macro call within the time limit: its result, or its error, with
    # the Excel state before and after it.
    param(
        [Parameter(Mandatory = $true)][string]$Case,
        [Parameter(Mandatory = $true)][string]$Macro
    )
    $before = Get-State
    $watchdog = Start-Watchdog -ProcessId $script:excelId
    try {
        $result = [string]$script:excel.Run("'$($script:workbook.Name)'!$Macro")
    }
    catch {
        $result = "ERROR: $($_.Exception.Message)"
    }
    Stop-Watchdog -Watchdog $watchdog
    Add-Record -Fields @("step", $Case, $Macro, $before, (Get-State), $result)
    Write-Host "${Case} ${Macro}: $result"
}

function Add-Cells {
    # Every non-empty cell of one output range.
    param(
        [Parameter(Mandatory = $true)][string]$Snapshot,
        [Parameter(Mandatory = $true)][string]$SheetName,
        [Parameter(Mandatory = $true)][int]$FirstRow,
        [Parameter(Mandatory = $true)][string]$FirstColumn,
        [Parameter(Mandatory = $true)][string]$LastColumn
    )
    $sheet = $script:workbook.Worksheets.Item($SheetName)
    $used = $sheet.UsedRange
    $lastRow = [Math]::Max($FirstRow + 1, $used.Row + $used.Rows.Count - 1)
    $values = $sheet.Range("$FirstColumn$($FirstRow):$LastColumn$lastRow").Value2
    $base = [int][char]$FirstColumn
    for ($row = $values.GetLowerBound(0); $row -le $values.GetUpperBound(0); $row++) {
        for ($column = $values.GetLowerBound(1); $column -le $values.GetUpperBound(1); $column++) {
            $value = $values.GetValue($row, $column)
            if ($null -eq $value) { continue }
            $address = "$([char]($base + $column - $values.GetLowerBound(1)))$($FirstRow + $row - $values.GetLowerBound(0))"
            if ($value -is [double]) { $kind = "number"; $text = $value.ToString("G17", $invariant) }
            elseif ($value -is [bool]) { $kind = "boolean"; $text = [string]$value }
            elseif ($value -is [string]) { $kind = "text"; $text = $value }
            else { $kind = "error"; $text = [string]$value }
            Add-Record -Fields @("cell", $Snapshot, $SheetName, $address, $kind, $text)
        }
    }
}

function Add-Snapshot {
    # The three output sheets as they are now.
    param([Parameter(Mandatory = $true)][string]$Name)
    Add-Record -Fields @("snapshot", $Name)
    Add-Cells -Snapshot $Name -SheetName "Results" -FirstRow 4 -FirstColumn "C" -LastColumn "Z"
    Add-Cells -Snapshot $Name -SheetName "LineCalc" -FirstRow 6 -FirstColumn "C" -LastColumn "Q"
    Add-Cells -Snapshot $Name -SheetName "Checks" -FirstRow 6 -FirstColumn "C" -LastColumn "H"
}

function Get-ParameterCell {
    # The value cell of a parameter of Params, found by its code.
    param([Parameter(Mandatory = $true)][string]$Code)
    $sheet = $script:workbook.Worksheets.Item("Params")
    for ($row = 6; $row -le 40; $row++) {
        if ([string]$sheet.Range("C$row").Value2 -eq $Code) { return $sheet.Range("E$row") }
    }
    throw "Params holds no parameter $Code."
}

function Set-NegativeAmount {
    # The input error of N1, N2, N4 and N6: the amount of H001 is -1.
    $sheet = $script:workbook.Worksheets.Item("HQLA")
    if ([string]$sheet.Range("C5").Value2 -ne "H001") { throw "HQLA row 5 does not hold H001." }
    $sheet.Range("G5").Value2 = [double]-1
}

function Invoke-Case {
    # One case on a fresh copy: its actions, then a snapshot.
    param(
        [Parameter(Mandatory = $true)][string]$Case,
        [Parameter(Mandatory = $true)][scriptblock]$Actions
    )
    Open-Workbook
    & $Actions
    Add-Snapshot -Name $Case
    Close-Workbook
}

function Invoke-Compile {
    # Debug > Compile of the VBA editor.
    $vbe = $script:excel.VBE
    $vbe.MainWindow.Visible = $true
    $control = $vbe.CommandBars.FindControl($msoControlButton, $compileControlId)
    if ($null -eq $control -or -not $control.Enabled) { throw "The VBA editor offers no Compile command." }
    $watchdog = Start-Watchdog -ProcessId $script:excelId
    try { $control.Execute() } catch { Write-Host "The Compile command raised an error: $($_.Exception.Message)" }
    Stop-Watchdog -Watchdog $watchdog
    if ($control.Enabled) { throw "The VBA project did not compile." }
    $vbe.MainWindow.Visible = $false
}

function Invoke-Button {
    # One button: its cell and macro as the sheet holds them, then that macro,
    # run by name, and its message box; for a command without one, the text
    # of Results C4.
    param(
        [Parameter(Mandatory = $true)][string]$SheetName,
        [Parameter(Mandatory = $true)][string]$Label
    )
    $sheet = $script:workbook.Worksheets.Item($SheetName)
    $sheet.Activate()
    $button = $null
    foreach ($shape in $sheet.Shapes) {
        if ([string]$shape.Name -like "Btn_*" -and [string]$shape.TextFrame2.TextRange.Text -eq $Label) { $button = $shape }
    }
    if ($null -eq $button) {
        Add-Record -Fields @("button", $SheetName, $Label, "", "", "no button", "", "")
        Write-Host "Button ${Label} (${SheetName}): not on the sheet"
        return
    }
    $cell = [string]$button.TopLeftCell.Address($false, $false)
    $macro = ([string]$button.OnAction).Split("!")[-1]
    $title = ""
    $text = ""
    if ([int]$button.Visible -eq 0) { $outcome = "hidden" }
    elseif ($macro -eq "") { $outcome = "no macro" }
    else {
        $outcome = "started"
        $watchdog = Start-Watchdog -ProcessId $script:excelId
        [KLcr.Dialogs]::Start($script:excelId)
        try { $null = $script:excel.Run("'$($script:workbook.Name)'!$macro") }
        catch { $outcome = "error: $($_.Exception.Message)" }
        finally { $messages = @([KLcr.Dialogs]::Stop()) }
        Stop-Watchdog -Watchdog $watchdog
        if ($messages.Count -gt 0) {
            $title = ($messages | ForEach-Object { $_[0] }) -join "`n"
            $text = ($messages | ForEach-Object { $_[1] }) -join "`n"
        }
        else {
            $title = "(no message box)"
            $text = "Results C4: $([string]$script:workbook.Worksheets.Item("Results").Range("C4").Value2)"
        }
    }
    Add-Record -Fields @("button", $SheetName, $Label, $cell, $macro, $outcome, $title, $text)
    Write-Host "Button ${Label} (${SheetName} ${cell}, macro ${macro}): $outcome; [$title] $text"
}

$worktree = $null
$worktreeAdded = $false
$vbomSaved = $false
$vbomPrevious = $null
$excel = $null
$excelId = 0
$workbook = $null
$failed = $false

try {
    if ($env:OS -ne "Windows_NT") { throw "This script needs Windows desktop Excel." }
    Initialize-Native
    if (Test-Path -LiteralPath $logPath) { Remove-Item -LiteralPath $logPath -Force }

    # 1. The worktree of the commit.
    $sha = [string](Invoke-Git -Folder $repo -Arguments @("rev-parse", "--verify", "$Commit^{commit}") | Select-Object -First 1)
    $worktree = Join-Path (Split-Path -Parent $repo) ("K-LCR-prototype-" + $sha.Substring(0, 12))
    if (Test-Path -LiteralPath $worktree) {
        $folder = $worktree
        $worktree = $null
        throw "A folder of an earlier run exists: $folder. Remove it with git worktree remove, then run again."
    }
    $null = Invoke-Git -Folder $repo -Arguments @("worktree", "add", "--detach", $worktree, $sha)
    $worktreeAdded = $true
    Write-Host "Worktree of ${sha}: added"

    # 2. The development workbook, built and compiled.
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

    $results = Join-Path $worktree "test-results"
    $null = New-Item -ItemType Directory -Force -Path $results
    $workbookPath = Join-Path $results "K-LCR_Development.xlsm"
    & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $worktree "tools\Sync-KLCR-VBA.ps1") `
        -WorkbookPath $workbookPath -RepoRoot $worktree -Mode Development -IncludeSheets -FromTemplate | Tee-Object -Variable syncOutput | Out-Null
    if ($LASTEXITCODE -ne 0) {
        $syncOutput | ForEach-Object { Write-Host $_ }
        throw "The synchronization failed with exit code $LASTEXITCODE."
    }
    Write-Host "Workbook: built from the template, development mode"
    $changes = @(Invoke-Git -Folder $worktree -Arguments @("status", "--porcelain", "--untracked-files=no"))
    if ($changes.Count -gt 0) { throw "The build changed $($changes.Count) tracked file(s)." }
    $manifest = [string](Invoke-Git -Folder $worktree -Arguments @("rev-parse", "HEAD:tools/vba-projects.json") | Select-Object -First 1)

    Open-Excel
    Open-Workbook
    Invoke-Compile
    Write-Host "Compile: PASS"
    Add-Record -Fields @("klcr-prototype-run", "1")
    foreach ($pair in @(
            @("commit", $sha),
            @("worktree", "clean"),
            @("manifest", $manifest),
            @("host", [string]$excel.Name),
            @("version", [string]$excel.Version),
            @("build", [string]$excel.Build),
            @("os", [string]$excel.OperatingSystem),
            @("vbe", [string]$excel.VBE.Version),
            @("windows", (Get-WindowsName)),
            @("decimal", [string]$excel.International($xlDecimalSeparator)),
            @("country", [string]$excel.International($xlCountrySetting)),
            @("compile", "PASS"))) {
        Add-Record -Fields @("meta", $pair[0], $pair[1])
    }
    Close-Workbook

    # 3. The unattended steps.
    Open-Workbook
    Invoke-Step -Case "BASE" -Macro "TEST_Engine.SelfTestReport"
    Invoke-Step -Case "BASE" -Macro "M_Main.AutomationRun"
    Add-Snapshot -Name "BASE"
    Invoke-Step -Case "BASE" -Macro "TEST_Engine.SelfTestReport"
    Invoke-Step -Case "BASE" -Macro "M_Main.AutomationValidate"
    Add-Snapshot -Name "BASE-VALIDATED"
    Close-Workbook

    Invoke-Case -Case "N1" -Actions {
        Set-NegativeAmount
        Invoke-Step -Case "N1" -Macro "M_Main.AutomationRun"
    }
    Invoke-Case -Case "N2" -Actions {
        Set-NegativeAmount
        (Get-ParameterCell -Code "WithholdIncomplete").Value2 = $false
        Invoke-Step -Case "N2" -Macro "M_Main.AutomationRun"
    }
    Invoke-Case -Case "N3" -Actions {
        $null = (Get-ParameterCell -Code "ReportingCcy").ClearContents()
        Invoke-Step -Case "N3" -Macro "M_Main.AutomationRun"
    }
    Invoke-Case -Case "N4" -Actions {
        Set-NegativeAmount
        Invoke-Step -Case "N4" -Macro "M_Main.AutomationValidate"
    }
    Invoke-Case -Case "N5" -Actions {
        Invoke-Step -Case "N5" -Macro "M_Main.AutomationRun"
        Invoke-Step -Case "N5" -Macro "M_Main.ClearOutputs"
    }
    Invoke-Case -Case "N6" -Actions {
        Invoke-Step -Case "N6" -Macro "M_Main.AutomationRun"
        Set-NegativeAmount
        Invoke-Step -Case "N6" -Macro "M_Main.AutomationValidate"
    }

    # 4. The macros assigned to the buttons, in a visible Excel.
    Open-Workbook
    $excel.Visible = $true
    Invoke-Button -SheetName "Results" -Label "Run LCR"
    Invoke-Button -SheetName "Results" -Label "Self-test"
    Invoke-Button -SheetName "HQLA" -Label "Validate inputs"
    Invoke-Button -SheetName "Results" -Label "Clear outputs"
    Add-Record -Fields @("end", "complete")
}
catch {
    $failed = $true
    Write-Host "FAILED: $($_.Exception.Message)"
}
finally {
    Close-Excel
    if ($vbomSaved) {
        if ($null -ne $vbomPrevious) {
            Set-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -Value $vbomPrevious -Type DWord
        }
        else {
            Remove-ItemProperty -LiteralPath $vbomPath -Name AccessVBOM -ErrorAction SilentlyContinue
        }
    }
    if ($log.Count -gt 0) {
        $null = New-Item -ItemType Directory -Force -Path $outputFolder
        [System.IO.File]::WriteAllText($logPath, ($log -join "`n") + "`n", (New-Object System.Text.UTF8Encoding($false)))
    }
    if ($worktreeAdded) {
        try { $null = Invoke-Git -Folder $repo -Arguments @("worktree", "remove", "--force", $worktree) }
        catch { Write-Host "WARNING: the worktree could not be removed: $worktree" }
    }
}

# 5. The check.
if ([string]::IsNullOrWhiteSpace($Python)) {
    $Python = Join-Path $repo ".venv\Scripts\python.exe"
    if (-not (Test-Path -LiteralPath $Python -PathType Leaf)) { $Python = "python" }
}
$previous = $ErrorActionPreference
$ErrorActionPreference = "Continue"
try {
    $report = @(& $Python (Join-Path $repo "tools\check_prototype_run.py") $logPath --root $repo 2>&1 | ForEach-Object { [string]$_ })
    $exitCode = $LASTEXITCODE
}
catch {
    $report = @("prototype-run: NOT_RUN (Python could not be started: $($_.Exception.Message))")
    $exitCode = 2
}
finally {
    $ErrorActionPreference = $previous
}
Write-Host ""
$report | ForEach-Object { Write-Host $_ }
if (Test-Path -LiteralPath $outputFolder) {
    [System.IO.File]::WriteAllText((Join-Path $outputFolder "prototype-run-report.txt"), ($report -join "`n") + "`n",
        (New-Object System.Text.UTF8Encoding($false)))
}
if ($failed) { $exitCode = 1 }
Write-Host ""
Write-Host "Log and report: test-results\prototype-run (exit code $exitCode)"
exit $exitCode
