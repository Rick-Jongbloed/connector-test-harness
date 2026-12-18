<#
.SYNOPSIS
    Long unattended test run, all steps chained:
      1. Syntax check of the connector scripts
      2. Mock suite (no tenant)
      3. Test groups: 8 distribution lists + 2 mail-enabled security groups via beta New-DistributionGroup (existing are skipped)
      4. Invoke-LiveTest -Mode Full: import (before) + bulk shared mailboxes + bulk groups + import (after) + comparison
    Stops when step 1 or 2 fails. Every step writes its own folder in .\results\.
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [int]$BulkRounds = 1,
    [int]$DistributionGroups = 8,
    [int]$SecurityGroups = 2,
    [int]$StateCheckDelaySeconds = 60,
    # Limit the test objects (0 = all from testinput.json), e.g. for a small trial run
    [int]$MaxUsers = 0,
    [int]$MaxSharedMailboxes = 0,
    [int]$MaxGroups = 0,
    # Send on Behalf is included by default; this switch tests Full Access and Send As only
    [switch]$SkipSendOnBehalf,
    # Log every Exchange Admin API call (routing headers per call) to api.jsonl, to see backend server switches
    [switch]$LogApiCalls
)

$started = Get-Date
function Step([string]$Text) { Write-Host ''; Write-Host "##### $(Get-Date -Format 'HH:mm:ss') $Text" -ForegroundColor Magenta }

Step '1/4 Syntax check'
& pwsh -NoProfile -File (Join-Path $PSScriptRoot 'Test-ScriptSyntax.ps1') -RepoPath $RepoPath
if ($LASTEXITCODE -ne 0) { throw 'Syntax check failed, long run stopped' }

Step '2/4 Mock suite'
& pwsh -NoProfile -File (Join-Path $PSScriptRoot 'Invoke-MockSuite.ps1') -RepoPath $RepoPath
if ($LASTEXITCODE -ne 0) { throw 'Mock suite failed, long run stopped' }

Step '3/4 Test groups (beta New-DistributionGroup)'
& pwsh -NoProfile -File (Join-Path $PSScriptRoot 'New-TestDistributionGroups.ps1') -Count $DistributionGroups -Type Distribution -NamePrefix 'dl_LiveTest' -AddToTestInput -RepoPath $RepoPath
& pwsh -NoProfile -File (Join-Path $PSScriptRoot 'New-TestDistributionGroups.ps1') -Count $SecurityGroups -Type Security -NamePrefix 'mesec_LiveTest' -AddToTestInput -RepoPath $RepoPath
# Not fatal: the live test continues with the groups that exist in testinput.json

Step '4/4 Live test (Full)'
& pwsh -NoProfile -File (Join-Path $PSScriptRoot 'Invoke-LiveTest.ps1') -Mode Full -BulkRounds $BulkRounds -Force -RepoPath $RepoPath `
    -StateCheckDelaySeconds $StateCheckDelaySeconds -MaxUsers $MaxUsers -MaxSharedMailboxes $MaxSharedMailboxes -MaxGroups $MaxGroups -SkipSendOnBehalf:$SkipSendOnBehalf -LogApiCalls:$LogApiCalls

Step "Done, total duration $([math]::Round(((Get-Date) - $started).TotalMinutes)) minutes"
