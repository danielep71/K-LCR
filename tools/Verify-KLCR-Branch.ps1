<#
.SYNOPSIS
Check out a branch of origin in a worktree of its own and run its checks:
the repository checks, and in the full mode the unattended Excel run.

.DESCRIPTION
For a pull request, or any branch, in one step and without changing the
checkout it is started from:

1. Fetches the branch from origin and reads its commit.
2. Adds a detached worktree of that commit next to the checkout, in
   K-LCR-verify-<first 12 characters of the commit>. The checkout itself,
   its branch and its local changes are left as they are.
3. Runs python tools/check.py --ci in the worktree (with -AllowMissing:
   --allow-missing, which ends INCOMPLETE when a tool is missing; never a
   pass).
4. Unless -Quick is given, runs tools\Run-KLCR-ExcelEvidence.ps1 of the
   worktree with -AllowVbomAccess: it builds, synchronizes, compiles and
   runs the neutral harness in Excel and checks the evidence against the
   commit (INSTALLATION.md, Recording host evidence).
5. Copies the worktree's test-results folder into the checkout's ignored
   test-results\verify\<branch>-<commit>\ folder, writes summary.txt there,
   and removes the worktree unless -KeepWorktree is given.
6. Prints a summary to report: the branch, the full commit, each result and
   the exit code.

It asks nothing. It writes only the worktree, the ignored test-results
folder of the checkout and, through the Excel run, the one registry value
that -AllowVbomAccess restores afterwards.

.PARAMETER Branch
The branch as GitHub shows it, for example feat/252-windows-launchers.

.PARAMETER RepoRoot
The checkout to start from. Default: the parent of this script's folder.

.PARAMETER Quick
Runs the repository checks only, without Excel.

.PARAMETER AllowMissing
Runs the repository checks with --allow-missing instead of --ci, for a
host without every tool of INSTALLATION.md (Developer setup).

.PARAMETER Python
The command that starts Python 3.13 for the repository checks. Default: the
checkout's .venv\Scripts\python.exe when it exists, otherwise "py -3" when
the Python launcher exists, otherwise "python". When it is a file, its folder
is put first on PATH during the checks, so that the tools installed beside
it (Ruff, mypy) are found. The Excel run receives it only when it is given
here.

.PARAMETER TimeoutSeconds
The time limit of each Excel step, passed to the Excel run. Default 600.

.PARAMETER KeepWorktree
Leaves the worktree in place after the run, to inspect it. Remove it later
with git worktree remove.

.NOTES
Requirements: Git, Python 3.13 and the tools of INSTALLATION.md (Developer
setup); for the full mode also Windows desktop Excel 64-bit. A worktree of
the same commit left by an earlier run must be removed first.

Exit codes: 0 every step that ran passed; 1 a step failed; 2 nothing failed
but a step did not run or ended INCOMPLETE or NOT_RUN.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-KLCR-Branch.ps1 -Branch feat/252-windows-launchers -Quick

Runs the repository checks of the branch.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-KLCR-Branch.ps1 -Branch release/0.3.0

Runs the repository checks and records the Excel run of the branch.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Branch,

    [Parameter(Mandatory = $false)]
    [string]$RepoRoot,

    [Parameter(Mandatory = $false)]
    [switch]$Quick,

    [Parameter(Mandatory = $false)]
    [switch]$AllowMissing,

    [Parameter(Mandatory = $false)]
    [string]$Python,

    [Parameter(Mandatory = $false)]
    [ValidateRange(30, 7200)]
    [int]$TimeoutSeconds = 600,

    [Parameter(Mandatory = $false)]
    [switch]$KeepWorktree
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Invoke-Git {
    # Run git in the checkout and return its output; stop on failure.
    param([Parameter(Mandatory = $true)][string[]]$Arguments)
    $output = & git -C $script:repo @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "git $($Arguments -join ' ') failed with exit code $LASTEXITCODE."
    }
    return $output
}

function Resolve-Python {
    # The command and arguments that start Python 3 for the checks.
    if (-not [string]::IsNullOrWhiteSpace($Python)) {
        # An existing file is one executable, even with spaces in its path,
        # taken as a full path so that a change of folder keeps it;
        # anything else is a command and its arguments, such as "py -3".
        if (Test-Path -LiteralPath $Python -PathType Leaf) {
            return , @((Resolve-Path -LiteralPath $Python).ProviderPath)
        }
        return , @($Python -split '\s+' | Where-Object { $_ })
    }
    $venv = Join-Path $script:repo ".venv\Scripts\python.exe"
    if (Test-Path -LiteralPath $venv -PathType Leaf) {
        return , @($venv)
    }
    if ($null -ne (Get-Command py -ErrorAction SilentlyContinue)) {
        return , @("py", "-3")
    }
    return , @("python")
}

function Get-Severity {
    # 0 pass, 1 fail, 2 not run or incomplete.
    param([Parameter(Mandatory = $true)][string]$Result)
    if ($Result -like "PASS*") { return 0 }
    if ($Result -like "FAIL*") { return 1 }
    return 2
}

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $scriptPath = $MyInvocation.MyCommand.Path
    if ([string]::IsNullOrWhiteSpace($scriptPath)) {
        throw "Cannot determine the script path; give -RepoRoot."
    }
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $scriptPath)
}
$script:repo = (Resolve-Path -LiteralPath $RepoRoot).ProviderPath
$Branch = $Branch.Trim()
if ($Branch.StartsWith("origin/")) {
    $Branch = $Branch.Substring(7)
}
if ($Branch -eq "" -or $Branch.StartsWith("-")) {
    throw "Not a branch name: '$Branch'."
}
$null = & git check-ref-format --branch $Branch
if ($LASTEXITCODE -ne 0) {
    throw "Not a valid branch name: '$Branch'."
}
if ((-not $Quick) -and $env:OS -ne "Windows_NT") {
    throw "The full mode needs Windows desktop Excel; use -Quick."
}

$mode = if ($Quick) { "quick (repository checks)" } else { "full (repository checks and Excel run)" }
$checks = "NOT_RUN: not reached"
$excel = if ($Quick) { "SKIPPED: quick mode" } else { "NOT_RUN: not reached" }
$sha = ""
$worktree = $null
$worktreeAdded = $false
$resultsCopy = $null

try {
    Write-Host "Fetching $Branch from origin..."
    $null = Invoke-Git -Arguments @("fetch", "--quiet", "origin", "+refs/heads/${Branch}:refs/remotes/origin/${Branch}")
    $sha = (Invoke-Git -Arguments @("rev-parse", "--verify", "refs/remotes/origin/${Branch}^{commit}")).Trim()
    $short = $sha.Substring(0, 12)

    $worktree = Join-Path (Split-Path -Parent $script:repo) "K-LCR-verify-$short"
    if (Test-Path -LiteralPath $worktree) {
        throw "A worktree of this commit already exists: $worktree. Remove it with git worktree remove, then run again."
    }
    Write-Host "Adding a detached worktree of $sha at $worktree..."
    $null = Invoke-Git -Arguments @("worktree", "add", "--quiet", "--detach", $worktree, $sha)
    $worktreeAdded = $true

    $pythonCommand = Resolve-Python
    $checkMode = if ($AllowMissing) { "--allow-missing" } else { "--ci" }
    Write-Host "Running the repository checks ($checkMode)..."
    # A Python given by path (such as the checkout's .venv) brings its own
    # tools, which check.py finds on PATH: put its folder first while it runs.
    $savedPath = $env:PATH
    if (Test-Path -LiteralPath $pythonCommand[0] -PathType Leaf) {
        $pythonFolder = Split-Path -Parent (Resolve-Path -LiteralPath $pythonCommand[0]).ProviderPath
        $env:PATH = $pythonFolder + [System.IO.Path]::PathSeparator + $env:PATH
    }
    Push-Location -LiteralPath $worktree
    try {
        $pythonExe = $pythonCommand[0]
        $pythonArgs = @()
        if ($pythonCommand.Count -gt 1) { $pythonArgs = $pythonCommand[1..($pythonCommand.Count - 1)] }
        & $pythonExe @pythonArgs (Join-Path "tools" "check.py") $checkMode
        $checkCode = $LASTEXITCODE
    }
    finally {
        Pop-Location
        $env:PATH = $savedPath
    }
    $report = Join-Path (Join-Path $worktree "test-results") "repository-integrity.json"
    $status = ""
    $missing = ""
    if (Test-Path -LiteralPath $report -PathType Leaf) {
        $data = Get-Content -LiteralPath $report -Raw | ConvertFrom-Json
        $status = [string]$data.status
        # The gates that did not run name the tool missing from PATH.
        $notRun = @($data.checks | Where-Object { $_.status -eq "not-run" } |
            ForEach-Object { ([string]$_.detail) -replace " not available$", "" } | Sort-Object -Unique)
        if ($notRun.Count -gt 0) {
            $missing = "; not run, missing from PATH: " + ($notRun -join ", ") +
                " (INSTALLATION.md, Developer setup)"
        }
    }
    if ($status -eq "pass" -and $checkCode -eq 0) {
        $checks = "PASS"
    }
    elseif ($status -eq "incomplete") {
        $checks = "INCOMPLETE (never a pass)$missing"
    }
    else {
        $checks = "FAIL: exit code $checkCode$missing"
    }

    if (-not $Quick) {
        Write-Host "Recording the Excel run..."
        $runner = Join-Path (Join-Path $worktree "tools") "Run-KLCR-ExcelEvidence.ps1"
        $runArgs = @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", $runner,
            "-AllowVbomAccess", "-TimeoutSeconds", [string]$TimeoutSeconds)
        if (-not [string]::IsNullOrWhiteSpace($Python)) {
            $runArgs += @("-Python", ($pythonCommand -join " "))
        }
        & powershell.exe @runArgs
        $excelCode = $LASTEXITCODE
        $excel = switch ($excelCode) {
            0 { "PASS" }
            2 { "NOT_RUN: exit code 2" }
            default { "FAIL: exit code $excelCode" }
        }
    }
}
catch {
    Write-Host "ERROR: $($_.Exception.Message)"
    if ($checks -like "NOT_RUN*") {
        $checks = "FAIL before the checks: $($_.Exception.Message)"
    }
    elseif ($excel -like "NOT_RUN*") {
        $excel = "FAIL: $($_.Exception.Message)"
    }
}
finally {
    if ($worktreeAdded) {
        $results = Join-Path $worktree "test-results"
        if (Test-Path -LiteralPath $results -PathType Container) {
            $safeBranch = $Branch -replace '[^A-Za-z0-9._-]', '-'
            $resultsCopy = Join-Path (Join-Path (Join-Path $script:repo "test-results") "verify") ($safeBranch + "-" + $sha.Substring(0, 12))
            if (Test-Path -LiteralPath $resultsCopy) {
                Remove-Item -LiteralPath $resultsCopy -Recurse -Force
            }
            $null = New-Item -ItemType Directory -Force -Path $resultsCopy
            Copy-Item -Path (Join-Path $results "*") -Destination $resultsCopy -Recurse -Force
        }
        if (-not $KeepWorktree) {
            & git -C $script:repo worktree remove --force $worktree
            if ($LASTEXITCODE -ne 0) {
                Write-Host "WARNING: the worktree could not be removed: $worktree"
            }
        }
    }
}

# A skipped Excel run (quick mode) does not count; otherwise the worst wins.
$exitCode = Get-Severity -Result $checks
if ($excel -notlike "SKIPPED*") {
    $excelSeverity = Get-Severity -Result $excel
    if ($excelSeverity -eq 1 -or ($excelSeverity -eq 2 -and $exitCode -eq 0)) {
        $exitCode = $excelSeverity
    }
}

$summary = @(
    "K-LCR branch verification",
    "Branch:     $Branch",
    "Commit:     $sha",
    "Mode:       $mode",
    "Checks:     $checks",
    "Excel run:  $excel"
)
if ($null -ne $resultsCopy) {
    $summary += "Results:    $resultsCopy"
}
if ($KeepWorktree -and $worktreeAdded) {
    $summary += "Worktree:   $worktree"
}
$summary += "Exit code:  $exitCode"
Write-Host ""
$summary | ForEach-Object { Write-Host $_ }
if ($null -ne $resultsCopy) {
    [System.IO.File]::WriteAllLines((Join-Path $resultsCopy "summary.txt"), [string[]]$summary)
}
exit $exitCode
