<#
.SYNOPSIS
    One run for the module-based ExchangeOnline connector, branch feature-exol-fixes-v4 (Windows PowerShell 5.1):
      1. checks that the repo is the ExchangeOnline repo and that the working folder is clean (only line-ending noise is reset)
      2. gets the branch from the bundle and checks it out
      3. Test-ScriptSyntax on the branch and on main (compare: only new findings are regressions)
      4. Test-PS51Compat on the branch
      5. Test-ExOModuleLive (live test, test tenant, no bulk, cleans up its own objects) - skip with -SkipLive
    Everything is written to results\<timestamp>_ExOv4\report.txt: paste that file back to Claude.
#>
[CmdletBinding()]
param(
    [string]$RepoPath = '',
    [string]$BundlePath = '',
    [switch]$SkipLive,
    # Get the branch from GitHub (origin, branch feature-exol-fixes-v4) instead of the bundle
    [switch]$FromFork,
    [string]$ForkUrl = 'https://github.com/Tools4everBV/HelloID-Conn-Prov-Target-ExchangeOnline',
    [switch]$SkipFetch
)
# Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of an advanced script: resolve here
$here = $PSScriptRoot
if (-not $RepoPath) { $RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\HelloID-Conn-Prov-Target-ExchangeOnline' }
if (-not $BundlePath) { $BundlePath = Join-Path (Split-Path $here -Parent) 'Claude outputs\exol-feature-exol-fixes-v4-full.bundle' }
$branch = 'feature-exol-fixes-v4'
$runFolder = Join-Path $here "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_ExOv4"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$report = Join-Path $runFolder 'report.txt'
function Write-Report([string]$Text, [string]$Color = 'Gray') {
    Write-Host $Text -ForegroundColor $Color
    Add-Content -LiteralPath $report -Value $Text -Encoding UTF8
}
function Invoke-Git {
    # Simple function (no [Parameter]/CmdletBinding): otherwise PowerShell binds git's "-v" to -Verbose
    $output = & git -C $RepoPath @args 2>&1
    $script:gitExit = $LASTEXITCODE
    (@($output) | ForEach-Object { "$_" }) -join "`n"
}
function Invoke-Check([scriptblock]$Block) {
    try { Write-Report ((& $Block *>&1 | Out-String)) }
    catch { Write-Report "ERROR in check: $($_.Exception.Message)" 'Red' }
}
function Step([string]$Title) { Write-Report ''; Write-Report "=== $Title ===" 'Yellow' }

try {
    Write-Report "ExO module check | PowerShell $($PSVersionTable.PSVersion) $($PSVersionTable.PSEdition) | repo: $RepoPath"
    if ($PSVersionTable.PSEdition -ne 'Desktop') { throw 'Run this in Windows PowerShell 5.1 (powershell.exe), not in pwsh' }

    Step '1. Repo check'
    if (-not (Test-Path -LiteralPath (Join-Path $RepoPath '.git'))) {
        Write-Report "Repo folder not found: cloning https://github.com/Tools4everBV/HelloID-Conn-Prov-Target-ExchangeOnline to $RepoPath"
        $cloneOut = & git clone https://github.com/Tools4everBV/HelloID-Conn-Prov-Target-ExchangeOnline $RepoPath 2>&1 | ForEach-Object { "$_" }
        Write-Report ($cloneOut -join "`n")
        if ($LASTEXITCODE -ne 0) { throw 'git clone failed' }
    }
    $remote = Invoke-Git remote -v
    Write-Report $remote
    if ($remote -notmatch 'Tools4everBV/HelloID-Conn-Prov-Target-ExchangeOnline(\.git)?\s') { throw 'This is not the ExchangeOnline repo (wrong remote). Stopped.' }
    $realChanges = Invoke-Git diff --ignore-cr-at-eol --stat
    if ($realChanges.Trim()) { Write-Report "Real changes in the working folder:`n$realChanges"; throw 'The working folder has real changes. Stopped, nothing was changed.' }
    $status = Invoke-Git status --porcelain
    if ($status.Trim()) { Write-Report 'Only line-ending differences: reset (git checkout -- .)'; $null = Invoke-Git checkout -- . }
    Write-Report "Branch now: $(Invoke-Git branch --show-current)"

    if (-not $SkipFetch) {
        Step '2. Branch from bundle'
        $source = $BundlePath
        if ($FromFork) { $source = $ForkUrl; Write-Report "Source: GitHub $ForkUrl (branch $branch)" }
        elseif (-not (Test-Path -LiteralPath $BundlePath)) { throw "Bundle not found: $BundlePath" }
        $fetchOut = Invoke-Git fetch $source "${branch}:refs/bundle/exol-v4" --force
        if ($script:gitExit -ne 0) { Write-Report $fetchOut; throw 'git fetch of the branch failed' }
        $exists = Invoke-Git rev-parse --verify --quiet "refs/heads/$branch"
        if ($script:gitExit -eq 0) {
            $null = Invoke-Git checkout $branch
            $mergeOut = Invoke-Git merge --ff-only refs/bundle/exol-v4
            Write-Report $mergeOut
            if ($script:gitExit -ne 0) { throw 'The local branch cannot be fast-forwarded to the bundle (it has other commits). Stopped.' }
        }
        else {
            $null = Invoke-Git checkout -b $branch refs/bundle/exol-v4
            if ($script:gitExit -ne 0) { throw 'checkout of the branch failed' }
        }
    }
    Write-Report (Invoke-Git log --oneline -3)
    if ((Invoke-Git branch --show-current).Trim() -ne $branch) { throw "Not on branch $branch. Stopped." }

    Step '3. Test-ScriptSyntax (branch)'
    Invoke-Check { & (Join-Path $here 'Test-ScriptSyntax.ps1') -RepoPath $RepoPath }
    Step '3b. Test-ScriptSyntax (main, for comparison)'
    $tmp = Join-Path $env:TEMP "exo-main-$(Get-Date -Format 'HHmmss')"
    try {
        $null = Invoke-Git worktree add --detach $tmp main
        if ($script:gitExit -ne 0) { Write-Report 'Could not create a worktree for main: comparison skipped.' 'Yellow' }
        else { Invoke-Check { & (Join-Path $here 'Test-ScriptSyntax.ps1') -RepoPath $tmp } }
    }
    finally { $null = Invoke-Git worktree remove --force $tmp }

    Step '4. Test-PS51Compat (branch)'
    Invoke-Check { & (Join-Path $here 'Test-PS51Compat.ps1') -Path $RepoPath }

    if (-not $SkipLive) {
        Step '5. Live test (5.1, no bulk)'
        & (Join-Path $here 'Test-ExOModuleLive.ps1') -RepoPath $RepoPath *>&1 | ForEach-Object { Add-Content -LiteralPath $report -Value "$_" -Encoding UTF8; Write-Host "$_" }
        $latest = Get-ChildItem (Join-Path $here 'results') -Directory -Filter '*_ExOModule' | Sort-Object Name | Select-Object -Last 1
        if ($latest) { Write-Report "Live test log: $(Join-Path $latest.FullName 'exomodule.log')" }
    }
}
catch {
    Write-Report "STOPPED: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
}
finally {
    Write-Report ''
    Write-Report "Report: $report" 'Cyan'
}
