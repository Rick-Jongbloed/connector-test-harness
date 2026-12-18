<#
.SYNOPSIS
    Runs the Entra live tests one after the other, unattended: first git pull (fast-forward only) of the connector repo,
    then task 15 (Test-EntraLiveFull.ps1) and task 16 (Test-EntraLifecycle.ps1). Ends with one summary of all tests.
    With -IncludeExOPort task 18 (Test-ExOPortLive.ps1: Exchange resources and dynamic permissions) runs first.
    Each test writes its own results folder; this script writes results\<timestamp>_EntraLiveAll\summary.log.
#>
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [switch]$SkipPull,
    [switch]$IncludeExOPort
)

$resultsRoot = Join-Path $PSScriptRoot 'results'
$runFolder = Join-Path $resultsRoot "$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_EntraLiveAll"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$summaryLog = Join-Path $runFolder 'summary.log'
function Write-Summary([string]$Text, [string]$Color = 'Gray') {
    $line = "$(Get-Date -Format 'HH:mm:ss') $Text"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $summaryLog -Value $line
}

if (-not $SkipPull) {
    $pull = & git -C $RepoPath pull --ff-only 2>&1
    Write-Summary "git pull: $(($pull | Select-Object -Last 1))" $(if ($LASTEXITCODE -eq 0) { 'Gray' } else { 'Red' })
}
Write-Summary "Repo $(& git -C $RepoPath rev-parse --abbrev-ref HEAD)@$(& git -C $RepoPath rev-parse --short HEAD)" 'Cyan'

$tests = @()
if ($IncludeExOPort) { $tests += @{ Name = '18 Exchange-port live'; Script = 'Test-ExOPortLive.ps1'; Suffix = 'ExOPortLive'; Log = 'exoport.log' } }
foreach ($test in $tests + @(
        @{ Name = '15 Entra live (fixes)'; Script = 'Test-EntraLiveFull.ps1'; Suffix = 'EntraLiveFull'; Log = 'entra-full.log' },
        @{ Name = '16 Entra lifecycle'; Script = 'Test-EntraLifecycle.ps1'; Suffix = 'EntraLifecycle'; Log = 'lifecycle.log' })) {
    Write-Summary "===== $($test.Name) started" 'Cyan'
    $before = @(Get-ChildItem -LiteralPath $resultsRoot -Directory -Filter "*_$($test.Suffix)" -ErrorAction SilentlyContinue | ForEach-Object FullName)
    & (Get-Process -Id $PID).Path -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot $test.Script) -RepoPath $RepoPath
    $folder = Get-ChildItem -LiteralPath $resultsRoot -Directory -Filter "*_$($test.Suffix)" | Where-Object { $_.FullName -notin $before } | Sort-Object Name | Select-Object -Last 1
    $result = if ($folder) { Get-Content -LiteralPath (Join-Path $folder.FullName $test.Log) -ErrorAction SilentlyContinue | Where-Object { $_ -match 'Result: ' } | Select-Object -Last 1 }
    Write-Summary "$($test.Name): $(if ($result) { $result -replace '^\S+ ', '' } else { 'no result line (test stopped?)' }) | $($folder.Name)" $(if ($result -and $result -notmatch 'FAIL') { 'Green' } else { 'Red' })
}
Write-Summary "Summary: $summaryLog"
