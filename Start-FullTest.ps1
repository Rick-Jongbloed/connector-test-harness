<#
.SYNOPSIS
    Complete test of the connector (test tenant only), all existing tests chained, with one summary at the end.
    Read-only tests first, then tests that change test data and restore it, the long bulk run last.

      1  Syntax check            all scripts: parse errors, unassigned REST calls, .NET types HelloID blocks
      2  Mock Exchange           grant/revoke scenarios without tenant (Invoke-MockSuite.ps1)
      3  Mock Entra              Entra script fixes without tenant (Invoke-EntraMockSuite.ps1)
      4  Entra live read-only    imports with $batch, uniquenessCheck, create DryRun (Test-EntraLive.ps1)
      5  Exchange import         permissions and import scripts of shared mailboxes and Exchange groups
      6  Exchange changes        lists, ExchangeObjectId, import, functional (Test-ExOChanges.ps1)
      7  Mailbox settings        folderPermission, outOfOffice, regionalConfiguration; restores the test user
      8  Paging                  all test users on one group/mailbox, import with and without paging; restores
      9  Functional              grant, grant again, revoke, revoke again per right and group
     10  Full bulk run           import before, bulk shared mailboxes + groups, import after, comparison (long)

    Steps 1 and 2 must pass, otherwise the run stops. Every step writes its own folder in .\results\; this script
    writes results\<timestamp>_FullTest\ with fulltest.log (console of all steps), summary.log and summary.json.

    Duration: steps 1-9 roughly 30-45 minutes, step 10 a few hours per bulk round (38 users x 22 mailboxes x 3 rights
    plus groups was about 2.5-3 hours per round). Use -SkipBulk for a run without step 10.
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [int]$BulkRounds = 1,
    [switch]$SkipBulk,
    # PowerShell for the live steps (4-13): pwsh (PowerShell 7, as the HelloID cloud agent), powershell
    # (Windows PowerShell 5.1) or both (first all live steps in PowerShell 7, then all again in 5.1).
    # Steps 1-3 (syntax and mocks) always run in pwsh: the mocks imitate PowerShell 7 errors.
    [ValidateSet('pwsh', 'powershell', 'both')][string]$LiveShell = 'pwsh',
    # Also the Entra live tests that create and delete test objects (task 15, 16) and the Exchange port test (task 18)
    [switch]$IncludeEntraLive,
    # git pull (fast-forward only) of the connector repo first
    [switch]$Pull,
    # Only these live steps, for example 11,12 (in every live shell) or PS7:11,PS5.1:5 (one shell). Steps 1-3 still run.
    [string[]]$Only = @(),
    # Skip the mock tests (steps 2 and 3); the syntax check always runs
    [switch]$SkipMocks
)

$ErrorActionPreference = 'Continue'
# With pwsh -File a list arrives as one string: split it
$Only = @($Only | ForEach-Object { "$_" -split '[,;\s]+' } | Where-Object { $_ })
$resultsRoot = Join-Path $PSScriptRoot 'results'
$runFolder = Join-Path $resultsRoot "$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_FullTest"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$fullLog = Join-Path $runFolder 'fulltest.log'
$summaryLog = Join-Path $runFolder 'summary.log'
function Write-Summary([string]$Text, [string]$Color = 'Gray') {
    Write-Host $Text -ForegroundColor $Color
    Add-Content -LiteralPath $summaryLog -Value $Text
}

if ($Pull) {
    $pullOutput = & git -C $RepoPath pull --ff-only 2>&1
    Write-Summary "git pull: $(($pullOutput | Select-Object -Last 1))" $(if ($LASTEXITCODE -eq 0) { 'Gray' } else { 'Red' })
}
$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null); $commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
$dirty = @(& git -C $RepoPath status --porcelain 2>$null).Count
$liveShells = if ($LiveShell -eq 'both') { @('pwsh', 'powershell') } else { @($LiveShell) }
$shellVersions = @{}
foreach ($shell in $liveShells) { $shellVersions[$shell] = "$(& $shell -NoProfile -Command '$PSVersionTable.PSVersion.ToString()')" }
Write-Summary "Live steps in $(($liveShells | ForEach-Object { "$_ $($shellVersions[$_])" }) -join ' and ')" 'Cyan'
Write-Summary "Full test | repo $branch@$commit$(if ($dirty) { " (+$dirty uncommitted changes)" }) | start $(Get-Date -Format 'yyyy-MM-dd HH:mm')" 'Cyan'

$steps = [System.Collections.Generic.List[object]]::new()

function Get-NewFolder([string]$Suffix, [string[]]$Before) {
    Get-ChildItem -LiteralPath $resultsRoot -Directory -Filter "*_$Suffix" -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -notin $Before } | Sort-Object Name | Select-Object -Last 1
}
function Get-LastMatch([string]$Path, [string]$Pattern) {
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    Get-Content -LiteralPath $Path | Where-Object { $_ -match $Pattern } | Select-Object -Last 1
}
function Read-LiveSummary([string]$Folder) {
    # Invoke-LiveTest summary.json: failed actions, false success, state mismatches, before/after differences
    $file = Join-Path $Folder 'summary.json'
    if (-not (Test-Path -LiteralPath $file)) { return @{ Pass = $false; Detail = 'no summary.json' } }
    $s = Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
    $failed = (@($s.Groups) | Measure-Object Failed -Sum).Sum
    $over30 = (@($s.Groups) | Measure-Object Over30Sec -Sum).Sum
    $mismatches = @($s.StateMismatches | Where-Object { $null -ne $_ }).Count
    $missing = @($s.BeforeAfter.UnexpectedMissing | Where-Object { $null -ne $_ }).Count
    $extra = @($s.BeforeAfter.UnexpectedExtra | Where-Object { $null -ne $_ }).Count
    $detail = "$($s.Actions) actions, failed $failed, >30s $over30, false success $($s.FalseSuccess), state mismatches $mismatches"
    if ($s.BeforeAfter) { $detail += ", before/after: missing $missing, extra $extra" }
    @{ Pass = ($failed -eq 0 -and $s.FalseSuccess -eq 0 -and $mismatches -eq 0 -and $missing -eq 0 -and $extra -eq 0); Detail = $detail }
}

function Invoke-Step {
    param(
        [string]$Number, [string]$Name, [string]$Script, [string[]]$Arguments = @(), [string]$Suffix,
        [string]$Kind,  # how the verdict is read: ExitCode | ResultLine | MockLog | LiveSummary | Paging
        [string]$Shell = 'pwsh'
    )
    if ($Only.Count -gt 0 -and $Number -notin '1', '2', '3') {
        $shellTag = if ($Shell -eq 'pwsh') { 'PS7' } else { 'PS5.1' }
        $wanted = @($Only | ForEach-Object { "$_".Trim() }) | Where-Object { $_ -eq $Number -or $_ -eq "$($shellTag):$Number" -or $_ -eq "$($Shell):$Number" }
        if (-not $wanted) { return [pscustomobject]@{ Pass = $true; Skipped = $true } }
    }
    $before = @(Get-ChildItem -LiteralPath $resultsRoot -Directory -ErrorAction SilentlyContinue | ForEach-Object FullName)
    Write-Host ''
    Write-Host "===== $Number $Name ($(Get-Date -Format 'HH:mm:ss'))" -ForegroundColor Cyan
    Add-Content -LiteralPath $fullLog -Value "===== $Number $Name ($(Get-Date -Format 'HH:mm:ss'))"
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    & $Shell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot $Script) -RepoPath $RepoPath @Arguments *>&1 |
        ForEach-Object { $line = "$_"; Write-Host $line; Add-Content -LiteralPath $fullLog -Value $line }
    $exitCode = $LASTEXITCODE
    $stopwatch.Stop()
    $folder = if ($Suffix) { Get-NewFolder -Suffix $Suffix -Before $before }

    $verdict = switch ($Kind) {
        'ExitCode' { @{ Pass = ($exitCode -eq 0); Detail = "exit code $exitCode" } }
        'ResultLine' {
            $line = if ($folder) { Get-LastMatch -Path (Get-ChildItem -LiteralPath $folder.FullName -Filter '*.log' | Select-Object -First 1).FullName -Pattern 'Result: \d+ of \d+' }
            if ($line -match 'Result: (\d+) of (\d+)') { @{ Pass = ($Matches[1] -eq $Matches[2]); Detail = ($line -replace '^\S+ ', '') } }
            else { @{ Pass = $false; Detail = 'no result line (step stopped?)' } }
        }
        'MockLog' {
            $line = if ($folder) { Get-LastMatch -Path (Join-Path $folder.FullName 'mock.log') -Pattern 'of \d+ passed' }
            if ($line -match '(\d+) of (\d+) passed') { @{ Pass = ($Matches[1] -eq $Matches[2]); Detail = $line } }
            else { @{ Pass = $false; Detail = 'no result line' } }
        }
        'LiveSummary' { if ($folder) { Read-LiveSummary -Folder $folder.FullName } else { @{ Pass = $false; Detail = 'no results folder' } } }
        'Paging' {
            $line = if ($folder) { Get-LastMatch -Path (Join-Path $folder.FullName 'paging.log') -Pattern 'Import with paging vs normal' }
            if ($line -match 'missing (\d+), extra (\d+)') { @{ Pass = ($Matches[1] -eq '0' -and $Matches[2] -eq '0'); Detail = ($line -replace '^\S+ ', '') } }
            else { @{ Pass = $false; Detail = 'no comparison line' } }
        }
    }
    $record = [pscustomobject]@{
        Step    = $Number; Name = $(if ($Number -notin '1', '2', '3') { "$Name [$(if ($Shell -eq 'pwsh') { 'PS7' } else { 'PS5.1' })]" } else { $Name }); Pass = [bool]$verdict.Pass; Detail = $verdict.Detail
        Minutes = [math]::Round($stopwatch.Elapsed.TotalMinutes, 1); Folder = $(if ($folder) { $folder.Name } else { '' })
    }
    $steps.Add($record)
    Write-Host ("----- {0} {1}: {2} | {3} | {4} min" -f $Number, $Name, $(if ($record.Pass) { 'PASS' } else { 'FAIL' }), $record.Detail, $record.Minutes) -ForegroundColor $(if ($record.Pass) { 'Green' } else { 'Red' })
    $record
}

# 1-3 without tenant; stop when the scripts themselves are not right
$s1 = Invoke-Step '1' 'Syntax check' 'Test-ScriptSyntax.ps1' -Suffix 'Syntax' -Kind 'ExitCode' -Shell 'pwsh'
if ($SkipMocks) { $s2 = [pscustomobject]@{ Pass = $true } }
else {
    $s2 = Invoke-Step '2' 'Mock Exchange' 'Invoke-MockSuite.ps1' -Suffix 'Mock' -Kind 'ExitCode' -Shell 'pwsh'
    $null = Invoke-Step '3' 'Mock Entra' 'Invoke-EntraMockSuite.ps1' -Suffix 'EntraMock' -Kind 'MockLog' -Shell 'pwsh'
}
if (-not ($s1.Pass -and $s2.Pass)) {
    Write-Host 'Syntax check or Exchange mock failed: the live tests are skipped' -ForegroundColor Red
}
else {
    foreach ($shell in $liveShells) {
        Write-Host "########## Live steps in $shell $($shellVersions[$shell])" -ForegroundColor Cyan
        # 4-5 read-only
        $null = Invoke-Step '4' 'Entra live read-only' 'Test-EntraLive.ps1' -Suffix 'EntraLive' -Kind 'ResultLine' -Shell $shell
        $null = Invoke-Step '5' 'Exchange import' 'Invoke-LiveTest.ps1' -Arguments @('-Mode', 'Import', '-Force') -Suffix 'Import' -Kind 'LiveSummary' -Shell $shell
        # 6-9 change test data and restore it
        $null = Invoke-Step '6' 'Exchange changes' 'Test-ExOChanges.ps1' -Suffix 'Changes' -Kind 'ResultLine' -Shell $shell
        $null = Invoke-Step '7' 'Mailbox settings' 'Test-ExOMailboxSettings.ps1' -Suffix 'MailboxSettings' -Kind 'ResultLine' -Shell $shell
        $null = Invoke-Step '8' 'Paging' 'Test-ExOPaging.ps1' -Arguments @('-Prepare') -Suffix 'Paging' -Kind 'Paging' -Shell $shell
        $null = Invoke-Step '9' 'Functional' 'Invoke-LiveTest.ps1' -Arguments @('-Mode', 'Functional', '-Force') -Suffix 'Functional' -Kind 'LiveSummary' -Shell $shell
        # 11-13 Entra live tests and the Exchange port test (create and delete their own test objects)
        if ($IncludeEntraLive) {
            $null = Invoke-Step '11' 'Entra live (all fixes)' 'Test-EntraLiveFull.ps1' -Suffix 'EntraLiveFull' -Kind 'ResultLine' -Shell $shell
            $null = Invoke-Step '12' 'Entra lifecycle' 'Test-EntraLifecycle.ps1' -Suffix 'EntraLifecycle' -Kind 'ResultLine' -Shell $shell
            $null = Invoke-Step '13' 'Exchange port (resources, sub permissions)' 'Test-ExOPortLive.ps1' -Suffix 'ExOPortLive' -Kind 'ResultLine' -Shell $shell
        }
    }
    # 10 long run
    if (-not $SkipBulk -and $Only.Count -eq 0) {
        # The import of the bulk run reads via another backend server: let the changes of step 9 replicate first, otherwise
        # the 'before' snapshot can still show a membership that step 9 removed seconds earlier (seen on 18-11-2026)
        Write-Host 'Waiting 2 minutes before the bulk run, so the changes of the previous steps have replicated' -ForegroundColor Yellow
        Start-Sleep -Seconds 120
        $null = Invoke-Step '10' "Full bulk run ($BulkRounds round(s))" 'Invoke-LiveTest.ps1' -Arguments @('-Mode', 'Full', '-Force', '-LogApiCalls', '-BulkRounds', "$BulkRounds") -Suffix 'Full' -Kind 'LiveSummary' -Shell $liveShells[0]
    }
}

Write-Summary ''
Write-Summary "Summary (end $(Get-Date -Format 'yyyy-MM-dd HH:mm'))" 'Cyan'
foreach ($s in $steps) {
    Write-Summary ("{0,-3} {1,-4} {2,-34} {3,6} min  {4}" -f $s.Step, $(if ($s.Pass) { 'PASS' } else { 'FAIL' }), $s.Name, $s.Minutes, $s.Detail) $(if ($s.Pass) { 'Green' } else { 'Red' })
}
$failedSteps = @($steps | Where-Object { -not $_.Pass })
Write-Summary ("Result: {0} of {1} steps passed{2}" -f ($steps.Count - $failedSteps.Count), $steps.Count, $(if ($failedSteps) { " - FAIL: $(($failedSteps.Name) -join '; ')" })) $(if ($failedSteps) { 'Red' } else { 'Green' })
[ordered]@{ Repo = "$branch@$commit"; LiveShells = @($liveShells | ForEach-Object { "$_ $($shellVersions[$_])" }); Steps = @($steps) } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $runFolder 'summary.json')
Write-Summary "Log: $runFolder"
