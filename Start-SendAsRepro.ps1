<#
.SYNOPSIS
    Reproduction test for the Send As deviations from the long run of 10-11-2026 (grant gone / revoke undone afterwards).
    Hypothesis: consecutive Send As writes on the same mailbox are processed by different domain controllers, and the
    mailbox ACL replicates as a whole, so the last write overwrites the earlier change.

    Runs Bulk twice with only Send As and logging of every API call (api.jsonl):
      1. MailboxFirst: all users on mailbox 1, then mailbox 2, ... (±1 second between writes on the same mailbox)
      2. UserFirst:    user 1 on all mailboxes, then user 2, ...    (±20 seconds between writes on the same mailbox)
    If the hypothesis is right, run 1 shows deviations and run 2 (almost) none.
    Each run: per round 836 grants + 836 revokes (38 users x 22 mailboxes), ±25 minutes per round.
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [int]$Rounds = 10,
    [int]$StateCheckDelaySeconds = 60,
    # Run only one order, e.g. -Orders MailboxFirst for a short run
    [ValidateSet('MailboxFirst', 'UserFirst')]
    [string[]]$Orders = @('MailboxFirst', 'UserFirst'),
    # Routing test, passed to Invoke-LiveTest (headers are changed by the harness, not by the connector)
    [ValidateSet('System', 'Mailbox')]
    [string]$AnchorMode = 'System',
    [switch]$PreferServerAffinity,
    # Fallback test: after each Send As action wait until another backend server shows the change (see Invoke-LiveTest)
    [switch]$CrossServerConfirm
)

$started = Get-Date
foreach ($order in $Orders) {
    Write-Host ''
    Write-Host "##### $(Get-Date -Format 'HH:mm:ss') Send As repro, order $order, $Rounds round(s), anchor $AnchorMode, affinity $([bool]$PreferServerAffinity), cross-server confirm $([bool]$CrossServerConfirm)" -ForegroundColor Magenta
    & pwsh -NoProfile -File (Join-Path $PSScriptRoot 'Invoke-LiveTest.ps1') -Mode Bulk -OnlyPermissions SendAs -Order $order `
        -BulkRounds $Rounds -StateCheckDelaySeconds $StateCheckDelaySeconds -LogApiCalls -Force -RepoPath $RepoPath `
        -AnchorMode $AnchorMode -PreferServerAffinity:$PreferServerAffinity -CrossServerConfirm:$CrossServerConfirm
}
Write-Host "##### Done, total duration $([math]::Round(((Get-Date) - $started).TotalMinutes)) minutes" -ForegroundColor Magenta
