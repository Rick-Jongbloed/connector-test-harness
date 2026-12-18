<#
.SYNOPSIS
    Night run: the three Send As routing/fallback tests one after the other (only Send As, order MailboxFirst, API logging):
      1. Fallback test (CrossServerConfirm): after each Send As action wait until another backend server shows the change.
         ±10 seconds per action, so ±4.5 hours per round (836 grants + 836 revokes).
      2. Test 7a: X-AnchorMailbox on the shared mailbox (Oid).        ±25 minutes per round.
      3. Test 7b: X-AnchorMailbox on the shared mailbox + affinity.   ±25 minutes per round.
    Each test writes its own folder in .\results\ (…_Bulk). Defaults: 1 + 4 + 4 rounds = ±8 hours.
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [int]$FallbackRounds = 1,
    [int]$RoutingRounds = 4
)

$started = Get-Date
$repro = Join-Path $PSScriptRoot 'Start-SendAsRepro.ps1'
function Step([string]$Text) { Write-Host ''; Write-Host "##### $(Get-Date -Format 'HH:mm:ss') $Text" -ForegroundColor Magenta }

Step "1/3 Fallback test (cross-server confirm), $FallbackRounds round(s)"
& pwsh -NoProfile -File $repro -Orders MailboxFirst -Rounds $FallbackRounds -CrossServerConfirm -RepoPath $RepoPath

Step "2/3 Test 7a (anchor on mailbox), $RoutingRounds round(s)"
& pwsh -NoProfile -File $repro -Orders MailboxFirst -Rounds $RoutingRounds -AnchorMode Mailbox -RepoPath $RepoPath

Step "3/3 Test 7b (anchor on mailbox + affinity), $RoutingRounds round(s)"
& pwsh -NoProfile -File $repro -Orders MailboxFirst -Rounds $RoutingRounds -AnchorMode Mailbox -PreferServerAffinity -RepoPath $RepoPath

Step "Done, total duration $([math]::Round(((Get-Date) - $started).TotalMinutes)) minutes"
